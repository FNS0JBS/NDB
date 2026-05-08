using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Data.SqlClient;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data;
using System.Text;


namespace Ndb8.Business

{
    public class NdbOfficeWriterNDBGETBFDLA : NdbOfficeWriterReport
    {
        //new protected Ndb8.Web.Header Header;
        //protected Ndb8.Web.TabMenu TabMenu;
        //AdminUserLookup AdminLookup = new AdminUserLookup();
        Lookup lookup = new Lookup();


        public NdbOfficeWriterNDBGETBFDLA()
        {
            this.ReportName = "NDBGetBFDLA";
        }
        protected void Page_Load(object sender, EventArgs e)
        {
            
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            
          ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/BFDLAforFYTemplate.xlsx";
            string strSqlDataTextRowCount = string.Empty;
            int cymonth, year;
            //get the forCYmonth for the latest submissions
            cymonth = lookup.getLatestMonthforBFDLA();
            year = cymonth / 100 + (cymonth % 100 > 9 ? 1 : 0);
            int preYear = Convert.ToInt32(year) - 1;

            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select RegionID, StateID,lookupID, Name,AgencyID,
                            case 
                            when substring(AgencyID,3,3)='990' then 'ITO'
                            else 'SA'
                            end  Type,
                            State, 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))
                            end 
                            as N12, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N13,

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N123,  
                           
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N14, 
                          
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))+Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N1234, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))
                            end 
                            as N15, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N16, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N156,
 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N17, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))+Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N1567

                            from 

                            (
                            select RegionID, lookupID, StateID, Name, AgencyID, State,  SubmissionID, ActiveMonth, N12,N13,N14,N15,N16,N17
                            from
                            (

                             select RegionID, lookupID, T.Name, R.AgencyID, case 
                            when substring(R.AgencyID,3,3)='990' then R.Name+ '= ITO'
                            else R.State
                            end as State, R.StateId,  'N'+ replace(Substring(FormcellId,13,LEN(formcellid)-12),'.','') as FormCellId,  CellValue, R.SubmissionID,
                            Case when TA.cymonthend>=$FiscalYear$*100+10  and TA.cymonthstart<=$PrevFY$*100+10 THEN 12
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart>$PrevFY$*100+12 then $FiscalYear$*100+10 -TA.cymonthstart
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 then 9+ $PrevFY$*100+12-TA.CYMonthStart+1
                            When TA.CYMonthEnd<$PrevFY$*100+10 then 0
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  12-($FiscalYear$*100+10-TA.CYMonthEnd)+1
                            when TA.cymonthend >=$PrevFY$*100+10 and TA.cymonthend<=$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  TA.CYMonthEnd-($PrevFY$*100+10)+1 
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 then $PrevFY$*100+12-TA.CYMonthStart+1+TA.CYMonthEnd-$FiscalYear$*100
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+12 then TA.CYMonthEnd -TA.CYMonthStart+1 
                            When TA.CYMonthStart>$FiscalYear$*100+9 then -1
                            end
                            as ActiveMonth
                            from TSubmissionDataRowBFDLA TSD
                            inner join 
                            (
                            select RI.AGENCYID, RI.STATE, RI.StateID,RI.NAME, RI.REGIONID,RI.RegionName, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                                         FROM 
			                            (SELECT   TS.AGENCYID, AG.STATE, AG.StateID, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID,  
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			                             TS.FORCYMONTH FROM TSubmissionBFDLA TS,  
			                            (SELECT APFW.AgencyId, S.NAME STATE, S.StateID, A.ShortNAME as Name, S.REGIONID, TR.Name as RegionName FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC'  AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
                                        Inner join TRegion TR on S.RegionID=TR.RegionID  
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09) 
			                            )RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			                            (SELECT   TS.AGENCYID,
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			                            FROM TSubmissionBFDLA TS,  (SELECT APFW.AgencyId FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
			                            Inner join TRegion TR on S.RegionID=TR.RegionID 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='WIC' and  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09)
			                            ) MX GROUP BY AGENCYID) MA 
			                            WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                             ) R 
                            on TSD.SubmissionID=R.SubmissionID
                            Inner join 
                            (select TAPW.CYMonthStart, TAPW.CYMonthEnd, TAPW.ProgramID, TAPW.AgencyID
                             from TAgency_ProgramWhen TAPW
                            where  TAPW.CYMonthStart<=($FiscalYear$*100+09) and TAPW.CYMonthEnd>=($PrevFY$*100+10) and ProgramId='WIC'
                            ) TA
                            on lookupID=TA.AgencyID and TA.ProgramId='WIC'
                            Inner join TAgency T
                            on T.AgencyID=TA.AgencyID
                             where SubString(TSD.FormcellID,14,3) in ('1.2','1.3','1.4','1.5','1.6','1.7') 

                            ) AS SourceTable
                             PIVOT (min(cellvalue) for formcellid In( N12,N13,N14,N15,N16,N17)) AS PivotTable
 
                            ) M

                            Union


                            select RegionID, StateID, State+ ' lookupid' as lookupid, (State+ ' State Mean') as Name,
                            case 
                            when len(Convert(varchar(2),StateID))=1 then '0'+ CONVERT(varchar(2),stateID)+'99000000' 
                            else CONVERT(varchar(2),stateID)+'99000000'
                            end as 
                            AgencyID, 
                            'SA' as Type,  State,  SUM(N12), SUM(N13), SUM(N123),SUM(N14), SUM(N1234),  SUM(N15), SUM(N16), SUM(N156), SUM(N17), Sum(N1567)
                            from 
                            (
                            select RegionID, StateID, Name, AgencyID, State,  SubmissionID, ActiveMonth, 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))
                            end 
                            as N12, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N13,

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N123,  

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N14, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))+Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N1234, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))
                            end 
                            as N15, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N16, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N156,
 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N17, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))+Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N1567
                            from
                            (

                             select RegionID, lookupID, R.Name, R.AgencyID, R.State, R.StateId,  'N'+ replace(Substring(FormcellId,13,LEN(formcellid)-12),'.','') as FormCellId,  CellValue, R.SubmissionID,
                            Case when TA.cymonthend>=$FiscalYear$*100+10  and TA.cymonthstart<=$PrevFY$*100+10 THEN 12
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart>$PrevFY$*100+12 then $FiscalYear$*100+10 -TA.cymonthstart
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 then 9+ $PrevFY$*100+12-TA.CYMonthStart+1
                            When TA.CYMonthEnd<$PrevFY$*100+10 then 0
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  12-($FiscalYear$*100+10-TA.CYMonthEnd)+1
                            when TA.cymonthend >=$PrevFY$*100+10 and TA.cymonthend<=$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  TA.CYMonthEnd-($PrevFY$*100+10)+1 
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 then $PrevFY$*100+12-TA.CYMonthStart+1+TA.CYMonthEnd-$FiscalYear$*100
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+12 then TA.CYMonthEnd -TA.CYMonthStart+1 
                            When TA.CYMonthStart>$FiscalYear$*100+9 then -1
                            end
                            as ActiveMonth
                            from TSubmissionDataRowBFDLA TSD
                            inner join 
                            (
                            select RI.AGENCYID, RI.STATE, RI.StateID,RI.NAME, RI.REGIONID,RI.RegionName, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                                         FROM 
			                            (SELECT   TS.AGENCYID, AG.STATE, AG.StateID, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID,  
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			                             TS.FORCYMONTH FROM TSubmissionBFDLA TS,  
			                            (SELECT APFW.AgencyId, S.NAME STATE, S.StateID, A.Shortname as Name, S.REGIONID, TR.Name as RegionName FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC'  AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
                                        Inner join TRegion TR on S.RegionID=TR.RegionID 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09) 
			                            )RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			                            (SELECT   TS.AGENCYID,
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			                            FROM TSubmissionBFDLA TS,  (SELECT APFW.AgencyId FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
			                            Inner join TRegion TR on S.RegionID=TR.RegionID 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='WIC' and  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09)
			                            ) MX GROUP BY AGENCYID) MA 
			                            WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                             ) R 
                            on TSD.SubmissionID=R.SubmissionID
                            Inner join 
                            (select TAPW.CYMonthStart, TAPW.CYMonthEnd, TAPW.ProgramID, TAPW.AgencyID
                             from TAgency_ProgramWhen TAPW
                            where  TAPW.CYMonthStart<=($FiscalYear$*100+09) and TAPW.CYMonthEnd>=($PrevFY$*100+10) and ProgramId='WIC'
                            ) TA
                            on lookupID=TA.AgencyID and TA.ProgramId='WIC'
                            Inner join TAgency T
                            on T.AgencyID=TA.AgencyID and substring(T.AgencyID,3,3)<>'990' 
                             where SubString(TSD.FormcellID,14,3) in ('1.2','1.3','1.4','1.5','1.6','1.7') 
                            ) AS SourceTable
                             PIVOT (min(cellvalue) for formcellid In( N12,N13,N14,N15,N16,N17)) AS PivotTable
                             ) as A 
 
                             group by RegionID, StateID, State,AgencyID,Name
                             having COUNT(AgencyID)>1
 
                             union 

                             select RegionID, StateID, 'ITO' as lookupID, Name+ '= ITO Mean',AgencyID,
                            case 
                            when substring(AgencyID,3,3)='990' then 'ITO'
                            else 'SA'
                            end  Type,
                            Name+ '= ITO' as State, SUM(N12), SUM(N13), SUM(N123),SUM(N14), SUM(N1234),  SUM(N15), SUM(N16), SUM(N156), SUM(N17), Sum(N1567)
                            from 

                            (
                            select RegionID, StateID, Name, AgencyID, State,  SubmissionID, ActiveMonth, 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))
                            end 
                            as N12, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N13,

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))
                            end 
                            as N123,  

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N14, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N12/ActiveMonth,0))+ Convert(int,round(N13/ActiveMonth,0))+Convert(int,round(N14/ActiveMonth,0))
                            end 
                            as N1234, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))
                            end 
                            as N15, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N16, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))
                            end 
                            as N156,
 
                            case when activeMonth=0 then 0 
                            else Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N17, 

                            case when activeMonth=0 then 0 
                            else Convert(int,round(N15/ActiveMonth,0))+ Convert(int,round(N16/ActiveMonth,0))+Convert(int,round(N17/ActiveMonth,0))
                            end 
                            as N1567
                            from
                            (

                             select RegionID, lookupID, R.Name, R.AgencyID, R.State, R.StateId,  'N'+ replace(Substring(FormcellId,13,LEN(formcellid)-12),'.','') as FormCellId,  CellValue, R.SubmissionID,
                            Case when TA.cymonthend>=$FiscalYear$*100+10  and TA.cymonthstart<=$PrevFY$*100+10 THEN 12
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart>$PrevFY$*100+12 then $FiscalYear$*100+10 -TA.cymonthstart
                            when TA.cymonthend>=$FiscalYear$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 then 9+ $PrevFY$*100+12-TA.CYMonthStart+1
                            When TA.CYMonthEnd<$PrevFY$*100+10 then 0
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  12-($FiscalYear$*100+10-TA.CYMonthEnd)+1
                            when TA.cymonthend >=$PrevFY$*100+10 and TA.cymonthend<=$PrevFY$*100+12 and TA.CYMonthStart<=$PrevFY$*100+10 then  TA.CYMonthEnd-($PrevFY$*100+10)+1 
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+10 and TA.cymonthstart<=$PrevFY$*100+12 then $PrevFY$*100+12-TA.CYMonthStart+1+TA.CYMonthEnd-$FiscalYear$*100
                            when TA.cymonthend <$FiscalYear$*100+10 and TA.cymonthend>$PrevFY$*100+12 and TA.CYMonthStart>$PrevFY$*100+12 then TA.CYMonthEnd -TA.CYMonthStart+1 
                            When TA.CYMonthStart>$FiscalYear$*100+9 then -1
                            end
                            as ActiveMonth
                            from TSubmissionDataRowBFDLA TSD
                            inner join 
                            (
                            select RI.AGENCYID, RI.STATE, RI.StateID,RI.NAME, RI.REGIONID,RI.RegionName, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                                         FROM 
			                            (SELECT   TS.AGENCYID, AG.STATE, AG.StateID, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID,  
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			                             TS.FORCYMONTH FROM TSubmissionBFDLA TS,  
			                            (SELECT APFW.AgencyId, S.NAME STATE, S.StateID, A.Shortname as Name, S.REGIONID, TR.Name as RegionName FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC'  AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
                                        Inner join TRegion TR on S.RegionID=TR.RegionID 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09) 
			                            )RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			                            (SELECT   TS.AGENCYID,
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			                            FROM TSubmissionBFDLA TS,  (SELECT APFW.AgencyId FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND ($FiscalYear$*100+09) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
			                            Inner join TRegion TR on S.RegionID=TR.RegionID 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='WIC' and  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN ($PrevFY$*100+10) AND ($FiscalYear$*100+09)
			                            ) MX GROUP BY AGENCYID) MA 
			                            WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                             ) R 
                            on TSD.SubmissionID=R.SubmissionID
                            Inner join 
                            (select TAPW.CYMonthStart, TAPW.CYMonthEnd, TAPW.ProgramID, TAPW.AgencyID
                             from TAgency_ProgramWhen TAPW
                            where  TAPW.CYMonthStart<=($FiscalYear$*100+09) and TAPW.CYMonthEnd>=($PrevFY$*100+10) and ProgramId='WIC'
                            ) TA
                            on lookupID=TA.AgencyID and TA.ProgramId='WIC'
                            Inner join TAgency T
                            on T.AgencyID=TA.AgencyID and substring(T.AgencyID,3,3)='990' 
                             where SubString(TSD.FormcellID,14,3) in ('1.2','1.3','1.4','1.5','1.6','1.7') 

                            ) AS SourceTable
                             PIVOT (min(cellvalue) for formcellid In( N12,N13,N14,N15,N16,N17)) AS PivotTable
                             ) as A 
 
                             group by RegionID, StateID, State,AgencyID,Name
                             having COUNT(AgencyID)>1

                            Union 

                            select RegionID,99 as StateID, RegionName+ ' lookupid' as lookupID,  
                                   RegionName + ' Mean' as Name, '9999999990' as AgencyID, 'SA' as Type, RegionName as STate, N22,N23,N22+N23 as N223,N24,N22+N23+N24 as N234, N25,N26,N25+N26 as N256, N27, N25+N26+N27 as N2567
                            from
                            (
                            select RegionID,RegionName, 'N'+ replace(Substring(FormcellId,13,LEN(formcellid)-12),'.','') as formcellID,Convert(int, Round(Sum(CellValue)/12,0)) as cellvalue
                            from 
                            ( 
                            select RegionID,RegionName,R.Name,R.AgencyID, FormCellId, CellValue
                            from TSubmissionDataBFDLA TSD
                            inner join 
                            (
                            select RI.AGENCYID, RI.STATE, RI.StateID,RI.NAME, RI.REGIONID,RI.RegionName, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                                         FROM 
			                            (SELECT   TS.AGENCYID, AG.STATE, AG.StateID, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID,  
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			                             TS.FORCYMONTH FROM TSubmissionBFDLA TS,  
			                            (SELECT APFW.AgencyId, S.NAME STATE, S.StateID, A.NAME, S.REGIONID, TR.Name as RegionName FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND ($FiscalYear$*100+9) between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
                                        Inner join TRegion TR on S.RegionID=TR.RegionID
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN $PrevFY$*100+10 AND $FiscalYear$*100+9 
			                            )RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			                            (SELECT   TS.AGENCYID,
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			                            FROM TSubmissionBFDLA TS,  (SELECT APFW.AgencyId FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND 201109 between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='WIC' and  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN $PrevFY$*100+10 AND $FiscalYear$*100+9
			                            ) MX GROUP BY AGENCYID) MA 
			                            WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                             ) R 
                            on TSD.SubmissionID=R.SubmissionID
                            where SubString(TSD.FormcellID,14,3) in ('2.2','2.3','2.4','2.5','2.6','2.7')
                            ) M

                            group by M.RegionID,M.RegionName, M.formcellID
                            ) 
                            AS SourceTable
                             PIVOT (min(cellvalue) for formcellid In( N22,N23,N24,N25,N26,N27)) AS PivotTable 
 
                             Union 


                             select -1 as RegionID, 100 as StateID, 'US Total' as lookupid, 'US Total Mean' as Name, '9999999999' as AgencyID, 'SA' as Type, 'US Total' as State, N22,N23,N22+N23 as N223,N24,N22+N23+N24 as N234, N25,N26,N25+N26 as N256, N27, N25+N26+N27 as N2567
                            from 
                            (
                            select 'N'+ replace(Substring(FormcellId,13,LEN(formcellid)-12),'.','') as formcellid,Convert(int,Round(Sum(CellValue)/12,0)) as cellvalue
                            from 
                            ( 
                            select RegionID,RegionName,R.Name,R.AgencyID, FormCellId, CellValue
                            from TSubmissionDataBFDLA TSD
                            inner join 
                            (
                            select RI.AGENCYID, RI.STATE, RI.StateID,RI.NAME, RI.REGIONID,RI.RegionName, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                                         FROM 
			                            (SELECT   TS.AGENCYID, AG.STATE, AG.StateID, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID,  
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			                             TS.FORCYMONTH FROM TSubmissionBFDLA TS,  
			                            (SELECT APFW.AgencyId, S.NAME STATE, S.StateID, A.NAME, S.REGIONID, TR.Name as RegionName FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND $FiscalYear$*100+9 between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
                                        Inner join TRegion TR on S.RegionID=TR.RegionID
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN $PrevFY$*100+10 AND $FiscalYear$*100+9 
			                            )RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			                            (SELECT   TS.AGENCYID,
			                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			                            FROM TSubmissionBFDLA TS,  (SELECT APFW.AgencyId FROM
			                            (Select Agencyid FROM TAgency_ProgramWhen where Programid ='WIC' AND $FiscalYear$*100+9 between CYMonthStart AND CYMonthEnd) APFW
			                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                            INNER JOIN TState S ON A.StateId = S.StateId 
			                            ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='WIC' and  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN $PrevFY$*100+10 AND $FiscalYear$*100+9 
			                            ) MX GROUP BY AGENCYID) MA 
			                            WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                             ) R 
                            on TSD.SubmissionID=R.SubmissionID
                            where SubString(TSD.FormcellID,14,3) in ('2.2','2.3','2.4','2.5','2.6','2.7')
                            ) M
                            group by formcellID
                            )  
                            AS SourceTable
                             PIVOT (min(cellvalue) for formcellid In( N22,N23,N24,N25,N26,N27)) AS PivotTable
 
                             order by RegionID, StateId,AgencyId
                             ");

            sqlDataTextRowCount.Replace("$FiscalYear$", year.ToString());
            sqlDataTextRowCount.Replace("$PrevFY$", preYear.ToString());

            strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            
            xlt.Open(templatePath);
            xlt.BindData(dsDataTextRow, "BFDLA", xlt.CreateDataBindingProperties());
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            xlt.Process();
            int dataRowCount = dsDataTextRow.Tables[0].Rows.Count;
            Workbook wb = xla.Open(xlt);
            Worksheet ws = wb[0];

            //initialize the starting and ending position
            int startPoint = 8;
            int endPoint = 8;
            SoftArtisans.OfficeWriter.ExcelWriter.Style style1 = wb.CreateStyle();
            style1.VerticalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Top;

            SoftArtisans.OfficeWriter.ExcelWriter.Style style3 = wb.CreateStyle();
            style3.Border[Border.Part.Top].Style = Border.LineStyle.Thick;
            style3.Border[Border.Part.Bottom].Style = Border.LineStyle.Thick;

            SoftArtisans.OfficeWriter.ExcelWriter.Style style2 = wb.CreateStyle();
            style2.VerticalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Bottom;
            style2.HorizontalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Left;


            string strState = string.Empty;
            for (int i = 8; i < dataRowCount + 8; i++)
            {
                //if the following record is in the same state or ITO 
                if (ws[i, 0].Value.ToString().Equals(strState))
                {
                    //if it is state or region or ITO Mean
                    if (ws[i, 1].Value.ToString().ToUpper().Equals(ws[i, 0].Value.ToString().ToUpper() + " State Mean".ToUpper()) || ws[i, 1].Value.ToString().ToUpper().Equals(ws[i, 0].Value.ToString().ToUpper() + " Mean".ToUpper()))
                    {
                        //if it is ITO Mean, we will replace '=ITO' with blank
                        if (strState.IndexOf("ITO") > 0)
                        {
                            strState = strState.Replace("= ITO", "");
                        }
                        //get the ending position
                        endPoint = i - 1;
                        Area ar = ws.CreateArea(startPoint, 0, endPoint - startPoint + 1, 1);
                        ar.ClearContent();
                        ar.MergeCells();
                        ws[startPoint, 0].Value = strState;
                        ar.ApplyStyle(style1);
                        Area ar1 = ws.CreateArea(startPoint, 11, endPoint - startPoint + 1, 1);
                        ar1.ClearContent();
                        ar1.MergeCells();
                        ws[startPoint, 11].Value = strState;
                        ar1.ApplyStyle(style1);

                        //clear the content and merge the column 1 and 2 to become one column
                        Area ar2 = ws.CreateArea(i, 0, 1, 2);
                        string str = String.Empty;
                        if (ws[i, 1].Value.ToString().ToUpper().IndexOf("ITO") > 0)
                        {
                            str = ws[i, 1].Value.ToString().Replace("= ITO", "");
                        }
                        else
                        {
                            str = ws[i, 1].Value.ToString();
                        }
                       
                        ar2.ClearContent();
                        ar2.MergeCells();
                        ws[i, 0].Value = str;
                        ar2.ApplyStyle(style2);

                        //clear the content and merge the column 1 and 2 to become one column 
                        Area ar3 = ws.CreateArea(i, 11, 1, 2); 
                        ar3.ClearContent();
                        ar3.MergeCells();
                        ws[i, 11].Value = str;
                        ar3.ApplyStyle(style2);

                        Area ar4 = ws.CreateArea(i, 0, 1, 22);
                        ar4.ApplyStyle(style3);

                    }

                }
                else
                {
                    //if ws[i,1] value =ws[i,0] + "Mean", we will get the information and assign them for the line.
                    if (ws[i, 1].Value.ToString().ToUpper().Equals(ws[i, 0].Value.ToString().ToUpper() + " Mean".ToUpper()))
                    {
                        //clear the contentf
                        Area ar2 = ws.CreateArea(i, 0, 1, 2);
                        string str = ws[i, 1].Value.ToString();
                        ar2.ClearContent();
                        //Merge column 1 and column 2 in the ith row
                        ar2.MergeCells();
                        ws[i, 0].Value = str;
                        ws[i, 0].ApplyStyle(style2);

                        //create a area starting from i row with 2 columns starting from index 0. oNly a row.
                        //clear content 
                        //Merge 2 column to become a column.
                        Area ar3 = ws.CreateArea(i, 11, 1, 2);
                        ar3.ClearContent();
                        ar3.MergeCells();
                        ws[i, 11].Value = str;
                        ws[i, 11].ApplyStyle(style2);
                        Area ar5 = ws.CreateArea(i, 0, 1, 22);
                        ar5.ApplyStyle(style3);

                    }
                        //the first column value is same to the second column value 
                    else if (ws[i, 1].Value.ToString().ToUpper().Equals(ws[i, 0].Value.ToString().ToUpper()))
                    {
                        //create an area to merge 
                        //clean the content 
                        //merge 2 columns (column 0, 1 to become one column)
                        Area ar2 = ws.CreateArea(i, 0, 1, 2);
                        string str = ws[i, 1].Value.ToString();
                        ar2.ClearContent();
                        ar2.MergeCells();
                        ws[i, 0].Value = str;
                        ws[i, 0].ApplyStyle(style2);
                        Area ar3 = ws.CreateArea(i, 11, 1, 2);
                        ar3.ClearContent();
                        ar3.MergeCells();
                        ws[i, 11].Value = str;
                        ws[i, 11].ApplyStyle(style2);

                        Area ar5 = ws.CreateArea(i, 0, 1, 22);
                        ar5.ApplyStyle(style3);
                    }
                    else
                    {
                        //if the agency is ITO,
                        if (ws[i, 0].Value.ToString().IndexOf("ITO") > 0)
                        {
                            if (ws[i, 0].Value.ToString().ToUpper().Equals(ws[i + 1, 0].Value.ToString().ToUpper()))
                            {
                                strState = ws[i, 0].Value.ToString();
                                startPoint = i;
                            }

                            else
                            {
                                strState = ws[i, 0].Value.ToString();
                                string[] strSplit = ws[i, 0].Value.ToString().Split(new char[] { '=' });
                                ws[i, 0].Value = strSplit[0];
                                ws[i, 11].Value = strSplit[0];
                                Area ar5 = ws.CreateArea(i, 0, 1, 22);
                                ar5.ApplyStyle(style3);
                                startPoint = i + 1;
                                endPoint = i + 1;

                            }
                        }
                        else
                        {

                            startPoint = i;
                            strState = ws[i, 0].Value.ToString();
                        }
                    }
                }
            }

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(xla, wb);
            xlt2.Process();
            return xlt2;

            //xlt2.Save(Page.Response, "GeneralBFDLA.xlsx", false);
        }

        protected override void GetTimeList()
        {
        }

        protected override void GetLocationList()
        {
        }
    }
}