using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;



namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt683B:NdbOfficeWriterReport
    {
        string year;
        protected int sheetNumber;
 
        protected int   BeginForCYMonth,EndForCYMonth;


        public NdbOfficeWriterNDBRpt683B()
        {
            this.ReportName = "NDBRpt683B";
        }

        //get the region based on StateID
        protected int GetRegion(string location)
        {
            StringBuilder sql = new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
            sql.Replace("$LOCATION$", location);
            int iRegionID = Convert.ToInt32(SqlAccess.ExecuteScalar(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, sql.ToString()));
            return iRegionID;
        }

        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR141-R1Y2KR.xlsx";
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(templatePath);
            xlt.Process();
            //get the current date, time and fiscal Year
            string reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            string reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
            string location = this.LocationIn.Split(new Char[] { ',' })[0];
            Workbook wb = xla.Open(xlt);
            Worksheet ws = wb[0];
            ws.Cells[0, 11].Value = reportDate;
            ws.Cells[1, 11].Value = reportTime;
            ws.Cells[3, 3].Value = "For FISCAL Year " + year;

            //create a query to get the latest submissions for  State Agency, ITO and Region SA, Region ITO, Region Total,  
            //US SA, US ITO and US Total
            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select A.ShortName as ShortName,A.Name, A.RegionID,A.StateID,A.AgencyID, LL.Letterofcreditnumber LOC,

N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,
N17A,N17B,N17C,N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,
N301,N311,N321,N331,N341,N351,N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

(SELECT distinct APFW.AgencyId, TS.NAME STATE, A.NAME, TS.Shortname, A.StateID, TS.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683B' and
				Programid ='WIC-FMNP' AND $EM$ BETWEEN CYMonthStart AND CYMonthEnd and substring(agencyid,3,2)!='99') APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState TS ON A.StateId = TS.StateId  $LO$
) as A

left join 

(
select    TA.AgencyID, 
	       Convert(int,N7A) as N7A,Convert(int,N7B) as N7B,Convert(int,N7C) as N7C,Convert(int,N8A) as N8A, Convert(int,N8B) as N8B,Convert(int, N8C) as N8C,
		   Convert(int,N9A) as N9A,Convert(int,N9B) as N9B,Convert(int,N9C) as N9C, Convert(int,N10A) as N10A,Convert(int,N10B) as N10B,Convert(int,N10C) as N10C,
		   Convert(int,N11A) as N11A,Convert(int, N11B) as N11B,Convert(int, N11C) as N11C, Convert(int,N12A) as N12A,Convert(int, N12B) as N12B,Convert(int, N12C) as N12C,
		   Convert(int,N13A) as N13A,Convert(int, N13B) as N13B,Convert(int,N13C) as N13C, Convert(int,N14A) as N14A,Convert(int, N14B) as N14B,Convert(int, N14C) as N14C,
		   Convert(int,N15A) as N15A,Convert(int, N15B) as N15B,Convert(int, N15C) as N15C,Convert(int, N16A) as N16A,Convert(int, N16B) as N16B,Convert(int,N16C) as N16C,
		   Convert(int,N17A) as N17A,Convert(int, N17B) as N17B,Convert(int, N17C) as N17C,Convert(int,N18aa) as N18aa,Convert(int, N18ab) as N18ab,Convert(int,N18ac) as N18ac,
		   Convert(int,N18ba) as N18ba,Convert(int, N18bb) as N18bb,Convert(int,N18bc) as N18bc,Convert(int,N18ca) as N18ca,Convert(int, N18cb) as N18cb,Convert(int,N18cc) as N18cc,
		   Convert(int, N19A) as N19A,Convert(int,N19B) as N19B,Convert(int,N19C) as N19C, Convert(int,N20A) as N20A,Convert(int, N20B) as N20B,Convert(int, N20C) as N20C,
		    Convert(int,N21A) as N21A,Convert(int, N21B) as N21B,Convert(int, N21C) as N21C, Convert(int,N22A1) as N22A1,Convert(decimal(18,2), N22B1) as N22B1,Convert(decimal(18,2), N22C1) as N22C1,
			Convert(decimal(18,2), N22D1) as N22D1,Convert(decimal(18,2), N22E1) as N22E1,Convert(int, N231) as N231,Convert(int, N241) as N241,Convert(int,N251) as N251,Convert(int, N261) as N261,
			Convert(int,N271) as N271,Convert(int,N281) as N281,Convert(int,N291) as N291,Convert(int,N301) as N301,Convert(int,N311) as N311,Convert(int,N321) as N321,
			Convert(int,N331) as N331,Convert(int,N341) as N341,Convert(int,N351) as N351,Convert(int,N361) as N361,Convert(int,N371) as N371,Convert(int,N381) as N381,Convert(int,N391) as N391,
			Convert(decimal(18,2),N401) as N401,Convert(int,N411) as N411,Convert(int,N421) as N421,Convert(decimal(18,2),N431) as N431
                                    from TSubmission683B TSU
                                    inner join  
								(
									SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
									N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,N361,N371,N381,N391,N401,N411,N421, N431
                                    FROM
									(  
                                    select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                    from TSubmissionData683B
                                    where SubmissionId in 
                                    (
                                    select TSFA.SubmissionID
                                    from 
                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                    case 
	                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                    from TSubmission683B
		                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP'
                                    )  TSFA
                                    inner join
                                    (
                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                            from 
                                            (
                                            select SubmissionID,forcymonth, AgencyID,
                                            case 
                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                else (ONCYMONTH*10 + REVISION) end as weight
                                            from TSubmission683B
                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP' and substring(agencyid,3,2)!='99'
                                            ) as A
                                                group by AgencyID, forCymonth
                                                ) as B
                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') in ('7A','7B','7C','8A','8B','8C','9A',
												'9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
												'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
												'19A','19B','19C','20A','20B','20C','21A','21B','21C','22A1','22b1','22C1','22d1','22E1','231','241','251','261','271','281','291','301','311','321','331','341','351','361','371','381','391','401','411','421','431')
										) AS SourceTable 
                                    PIVOT
                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
									N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
										) A
                                    on TSu.SubmissionId=A.SubmissionId 
                                    inner join TAgency TA 
                                    on TA.AgencyID=TSu.AgencyId 
                                    inner join TState TS
                                    on TS.StateId=TA.StateId $LO$
	) as temp
	on temp.agencyID=A.AgencyID
	left JOIN TLETTEROFCREDIT  LL ON LL.Agencyid = A.AGENCYID AND
						LL.Programid = 'WIC-FMNP' and LL.CYMONTHSTART < = $EM$ AND LL.CYMONTHEND >= $EM$

Union 

select A.ShortName+A.AgencyID,A.Name, A.RegionID,A.StateID,A.AgencyID, LL.Letterofcreditnumber LOC,
N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

(SELECT distinct APFW.AgencyId, TS.NAME STATE, A.NAME, TS.Shortname, A.StateID, TS.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683B' and
				Programid ='WIC-FMNP' AND $EM$ BETWEEN CYMonthStart AND CYMonthEnd and substring(agencyid,3,2)='99') APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState TS ON A.StateId = TS.StateId $LO$
) as A

left join 

(
select    TA.AgencyID, 
	        Convert(int,N7A) as N7A,Convert(int,N7B) as N7B,Convert(int,N7C) as N7C,Convert(int,N8A) as N8A, Convert(int,N8B) as N8B,Convert(int, N8C) as N8C,
		   Convert(int,N9A) as N9A,Convert(int,N9B) as N9B,Convert(int,N9C) as N9C, Convert(int,N10A) as N10A,Convert(int,N10B) as N10B,Convert(int,N10C) as N10C,
		   Convert(int,N11A) as N11A,Convert(int, N11B) as N11B,Convert(int, N11C) as N11C, Convert(int,N12A) as N12A,Convert(int, N12B) as N12B,Convert(int, N12C) as N12C,
		   Convert(int,N13A) as N13A,Convert(int, N13B) as N13B,Convert(int,N13C) as N13C, Convert(int,N14A) as N14A,Convert(int, N14B) as N14B,Convert(int, N14C) as N14C,
		   Convert(int,N15A) as N15A,Convert(int, N15B) as N15B,Convert(int, N15C) as N15C,Convert(int, N16A) as N16A,Convert(int, N16B) as N16B,Convert(int,N16C) as N16C,
		   Convert(int,N17A) as N17A,Convert(int, N17B) as N17B,Convert(int, N17C) as N17C,Convert(int,N18aa) as N18aa,Convert(int, N18ab) as N18ab,Convert(int,N18ac) as N18ac,
		   Convert(int,N18ba) as N18ba,Convert(int, N18bb) as N18bb,Convert(int,N18bc) as N18bc,Convert(int,N18ca) as N18ca,Convert(int, N18cb) as N18cb,Convert(int,N18cc) as N18cc,
		   Convert(int, N19A) as N19A,Convert(int,N19B) as N19B,Convert(int,N19C) as N19C, Convert(int,N20A) as N20A,Convert(int, N20B) as N20B,Convert(int, N20C) as N20C,
		    Convert(int,N21A) as N21A,Convert(int, N21B) as N21B,Convert(int, N21C) as N21C, Convert(int,N22A1) as N22A1,Convert(decimal(18,2), N22B1) as N22B1,Convert(decimal(18,2), N22C1) as N22C1,
			Convert(decimal(18,2), N22D1) as N22D1,Convert(decimal(18,2), N22E1) as N22E1,Convert(int, N231) as N231,Convert(int, N241) as N241,Convert(int,N251) as N251,Convert(int, N261) as N261,
			Convert(int,N271) as N271,Convert(int,N281) as N281,Convert(int,N291) as N291,Convert(int,N301) as N301,Convert(int,N311) as N311,Convert(int,N321) as N321,
			Convert(int,N331) as N331,Convert(int,N341) as N341,Convert(int,N351) as N351,Convert(int,N361) as N361,Convert(int,N371) as N371,Convert(int,N381) as N381,Convert(int,N391) as N391,
			Convert(decimal(18,2),N401) as N401,Convert(int,N411) as N411,Convert(int,N421) as N421,Convert(decimal(18,2),N431) as N431
                                    from TSubmission683B TSU
                                    inner join  
								(
									SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
                                          N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
                                           N361,N371,N381,N391,N401,N411,N421, N431

                                    FROM
									(  
                                    select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                    from TSubmissionData683B
                                    where SubmissionId in 
                                    (
                                    select TSFA.SubmissionID
                                    from 
                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                    case 
	                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                    from TSubmission683B
		                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP'
                                    )  TSFA
                                    inner join
                                    (
                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                            from 
                                            (
                                            select SubmissionID,forcymonth, AgencyID,
                                            case 
                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                else (ONCYMONTH*10 + REVISION) end as weight
                                            from TSubmission683B
                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP' and substring(agencyid,3,2)='99'
                                            ) as A
                                                group by AgencyID, forCymonth
                                                ) as B
                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') in ('7A','7B','7C','8A','8B','8C','9A',
												'9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
												'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
												'19A','19B','19C','20A','20B','20C','21A','21B','21C','22A1','22b1','22C1','22d1','22E1','231','241','251','261','271','281','291','301','311','321','331','341','351','361','371','381','391','401','411','421','431')
										) AS SourceTable 
                                    PIVOT
                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
                                                                     N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N22A1,N22B1,N22C1,N22D1,N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
                                                                     N361,N371,N381,N391,N401,N411,N421, N431
                                     )) AS PivotTable
										) A
                                    on TSu.SubmissionId=A.SubmissionId 
                                    inner join TAgency TA 
                                    on TA.AgencyID=TSu.AgencyId 
                                    inner join TState TS
                                    on TS.StateId=TA.StateId $LO$
	) as temp
	on temp.agencyID=A.AgencyID
	left JOIN TLETTEROFCREDIT  LL ON LL.Agencyid = A.AGENCYID AND
						LL.Programid = 'WIC-FMNP' and LL.CYMONTHSTART < = $EM$ AND LL.CYMONTHEND >= $EM$

Union

select A.ShortName+ ' SA TOT',A.Name, A.RegionID,97 as stateID, Null as AgencyID, null as  LOC,
N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1, NULL as N22C1, NULL as N22D1, NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

(SELECT distinct R.REGIONID, R.name, R.ShortName FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683B' and
				Programid ='WIC-FMNP' AND $EM$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState TS ON A.StateId = TS.StateId 
				Inner Join TRegion R on TS.RegionID=R.RegionID
				$LO1$
) as A

left join 
(
select TR.Name, TR.shortName, TR.RegionID, 99 as TStateID, null as TAgencyID,
    Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C, Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,
	Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,Convert(decimal(18,2), Sum(N401)) as N401,
	Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, 
 N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                   
from TSubmission683B TSU
inner join  
(
SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431                                                                   
FROM
(  
select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
from TSubmissionData683B
where SubmissionId in 
(
select TSFA.SubmissionID
from 
    ( select SubmissionID, ForCyMonth,AgencyID,
	case 
	when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	else (ONCYMONTH*10 + REVISION) end as weight
	from TSubmission683B
		where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP' and substring(agencyid,3,2)!='99'
)  TSFA
inner join
(
        select  AgencyID, forCYmonth, MAX(weight) as weight
        from 
        (
        select SubmissionID,forcymonth, AgencyID,
        case 
            when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
            else (ONCYMONTH*10 + REVISION) end as weight
        from TSubmission683B
        where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP'
        ) as A
            group by AgencyID, forCymonth
            ) as B
            on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') 
	 in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
		'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
		'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
		'341','351','361','371','381','391','401','411','421','431')
	) AS SourceTable 
PIVOT
(min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,N361,N371,N381,N391,N401,N411,N421, N431)) 
AS PivotTable
) A
on TSu.SubmissionId=A.SubmissionId 
inner join TAgency TA 
on TA.AgencyID=TSu.AgencyId 
inner join TState TS
on TS.StateId=TA.StateId $LO1$
) as Temp
Inner Join TRegion TR 
on TR.regionID=temp.RegionID
group by  TR.RegionID,TR.Name,TR.shortName
) as Temp1
on temp1.regionID=A.regionid 

	union 

	select A.ShortName+ ' INDIAN TOT',A.Name, A.RegionID,98 as stateID, Null as AgencyID, null as  LOC,
 N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1,NULL as N22C1,NULL as N22D1, NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

(SELECT distinct R.REGIONID, R.name, R.ShortName FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683B' and
				Programid ='WIC-FMNP' AND $EM$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState TS ON A.StateId = TS.StateId 
				Inner Join TRegion R on TS.RegionID=R.RegionID $LO1$
) as A

left join 
(
select TR.Name, TR.shortName, TR.RegionID, 99 as TStateID, null as TAgencyID,
    Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C, Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,
	Convert(decimal(18,2), Sum(N401)) as N401,Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, 
 N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,N18aa,N18ab,N18ac,
N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    from TSubmission683B TSU
                                                                    inner join  
																(
																  SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
																		N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
																		N361,N371,N381,N391,N401,N411,N421, N431
                                                                    FROM
																  (  
                                                                   select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                                                    from TSubmissionData683B
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission683B
		                                                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP' and substring(agencyid,3,2)='99'
                                                                    )  TSFA
                                                                    inner join
                                                                    (
                                                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                            from 
                                                                            (
                                                                            select SubmissionID,forcymonth, AgencyID,
                                                                            case 
                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                            from TSubmission683B
                                                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') 
																		 in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
		'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
		'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
		'341','351','361','371','381','391','401','411','421','431')
		) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
																	  ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId $LO1$
		) as Temp
		Inner Join TRegion TR 
		on TR.regionID=temp.RegionID
		group by  TR.RegionID,TR.Name,TR.shortName
		) as Temp1
		on temp1.regionID=A.regionid 


		union 

	select A.ShortName+ ' TOT',A.Name, A.RegionID,99 as stateID, Null as AgencyID, null as  LOC,

N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1,NULL as N22C1,NULL as N22D1,NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

(SELECT distinct R.REGIONID, R.name, R.ShortName FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683B' and
				Programid ='WIC-FMNP' AND $EM$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState TS ON A.StateId = TS.StateId 
				Inner Join TRegion R on TS.RegionID=R.RegionID $LO1$
) as A

left join 
(
select TR.Name, TR.shortName, TR.RegionID, 99 as TStateID, null as TAgencyID,
    Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C, Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,
	Convert(decimal(18,2), Sum(N401)) as N401,Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    from TSubmission683B TSU
                                                                    inner join  
																(
																  SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    FROM
																  (  
                                                                   select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                                                    from TSubmissionData683B
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission683B
		                                                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP' 
                                                                    )  TSFA
                                                                    inner join
                                                                    (
                                                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                            from 
                                                                            (
                                                                            select SubmissionID,forcymonth, AgencyID,
                                                                            case 
                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                            from TSubmission683B
                                                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','')  
																		in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
																			'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
																			'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
																			'341','351','361','371','381','391','401','411','421','431')
																	  ) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
																	  ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId $LO1$
		) as Temp
		Inner Join TRegion TR 
		on TR.regionID=temp.RegionID
		group by  TR.RegionID,TR.Name,TR.shortName
		) as Temp1
		on temp1.regionID=A.regionid 

	Union 

	


select 'US SA TOT',A.Name, A.RegionID, A.stateID, Null as AgencyID, LOC,

N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1,NULL as N22C1,NULL as N22D1,NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

( select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 97 as StateID, null as TAgencyID, NULL as LOC
) as A

left join 
(


 select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 99 as TStateID, null as TAgencyID,
        Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C, Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,
	Convert(decimal(18,2), Sum(N401)) as N401,Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    from TSubmission683B TSU
                                                                    inner join  
																(
																  SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    FROM
																  (  
                                                                   select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                                                    from TSubmissionData683B
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission683B
		                                                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP'
                                                                    )  TSFA
                                                                    inner join
                                                                    (
                                                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                            from 
                                                                            (
                                                                            select SubmissionID,forcymonth, AgencyID,
                                                                            case 
                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                            from TSubmission683B
                                                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP' and substring(agencyid,3,2)!='99'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') 
																		in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
																			'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
																			'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
																			'341','351','361','371','401','411','421','431')
																		) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
																	  ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId 
																	
		) as Temp
	) as temp1
	on A.name=temp1.Name
		 
  union

  select 'US INDIAN TOT',A.Name, A.RegionID, A.stateID, Null as AgencyID, LOC,

N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1,NULL as N22C1,NULL as N22D1,NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

( select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 98 as StateID, null as TAgencyID, NULL as LOC
) as A

left join 
(


 select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 99 as TStateID, null as TAgencyID,
        Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C,Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,
	Convert(decimal(18,2), Sum(N401)) as N401,
	Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    from TSubmission683B TSU
                                                                    inner join  
																(
																  SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    FROM
																  (  
                                                                   select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                                                    from TSubmissionData683B
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission683B
		                                                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP'
                                                                    )  TSFA
                                                                    inner join
                                                                    (
                                                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                            from 
                                                                            (
                                                                            select SubmissionID,forcymonth, AgencyID,
                                                                            case 
                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                            from TSubmission683B
                                                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP' and substring(agencyid,3,2)='99'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') 
																		in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
																			'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
																			'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
																			'341','351','361','371','381','391','401','411','421','431')
																		) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
																	  ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId 
		) as Temp
	) as temp1
	on A.name=temp1.Name

 union 
select A.ShortName+ ' TOT',A.Name, A.RegionID, A.stateID, Null as AgencyID, LOC,
N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,NULL as N22A1,NULL as N22B1,NULL as N22C1,NULL as N22D1,NULL as N22E1,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,Convert(int,N401) as N401,N411,N421, convert(int,N431) as N431, (N381+N391) as N389, (N411+N421) as N412,
case 
when N401 is not null and N401<>0
then Convert(decimal(18,4),N431/N401)
else NULL 
end as N432  
from 

( select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 99 as StateID, null as TAgencyID, NULL as LOC
) as A

left join 
(


 select  'US Total' as Name, 'US' as shortName, -1 as RegionID, 99 as TStateID, null as TAgencyID,
        Convert(int, Sum(N7A)) as N7A,Convert(int, Sum(N7B)) as N7B,Convert(int, Sum(N7C)) as N7C,Convert(int, Sum(N8A)) as N8A, Convert(int, Sum(N8B)) as N8B,Convert(int, Sum( N8C)) as N8C,
	Convert(int, Sum(N9A)) as N9A,Convert(int, Sum(N9B)) as N9B,Convert(int, Sum(N9C)) as N9C, Convert(int, Sum(N10A)) as N10A,Convert(int, Sum(N10B)) as N10B,Convert(int, Sum(N10C)) as N10C,
	Convert(int, Sum(N11A)) as N11A,Convert(int, Sum( N11B)) as N11B,Convert(int, Sum( N11C)) as N11C, Convert(int, Sum(N12A)) as N12A,Convert(int, Sum( N12B)) as N12B,Convert(int, Sum( N12C)) as N12C,
	Convert(int, Sum(N13A)) as N13A,Convert(int, Sum( N13B)) as N13B,Convert(int, Sum(N13C)) as N13C, Convert(int, Sum(N14A)) as N14A,Convert(int, Sum( N14B)) as N14B,Convert(int, Sum( N14C)) as N14C,
	Convert(int, Sum(N15A)) as N15A,Convert(int, Sum( N15B)) as N15B,Convert(int, Sum( N15C)) as N15C,Convert(int, Sum( N16A)) as N16A,Convert(int, Sum( N16B)) as N16B,Convert(int, Sum(N16C)) as N16C,
	Convert(int, Sum(N17A)) as N17A,Convert(int, Sum( N17B)) as N17B,Convert(int, Sum( N17C)) as N17C,Convert(int, Sum(N18aa)) as N18aa,Convert(int, Sum( N18ab)) as N18ab,Convert(int, Sum(N18ac)) as N18ac,
	Convert(int, Sum(N18ba)) as N18ba,Convert(int, Sum( N18bb)) as N18bb,Convert(int, Sum(N18bc)) as N18bc,Convert(int, Sum(N18ca)) as N18ca,Convert(int, Sum( N18cb)) as N18cb,Convert(int, Sum(N18cc)) as N18cc,
	Convert(int, Sum( N19A)) as N19A,Convert(int, Sum(N19B)) as N19B,Convert(int, Sum(N19C)) as N19C, Convert(int, Sum(N20A)) as N20A,Convert(int, Sum( N20B)) as N20B,Convert(int, Sum( N20C)) as N20C,
	Convert(int, Sum(N21A)) as N21A,Convert(int, Sum( N21B)) as N21B,Convert(int, Sum( N21C)) as N21C, Convert(int, Sum( N231)) as N231,Convert(int, Sum( N241)) as N241,Convert(int, Sum(N251)) as N251,Convert(int, Sum( N261)) as N261,
	Convert(int, Sum(N271)) as N271,Convert(int, Sum(N281)) as N281,Convert(int, Sum(N291)) as N291,Convert(int, Sum(N301)) as N301,Convert(int, Sum(N311)) as N311,Convert(int, Sum(N321)) as N321,
	Convert(int, Sum(N331)) as N331,Convert(int, Sum(N341)) as N341,Convert(int, Sum(N351)) as N351,Convert(int, Sum(N361)) as N361,Convert(int, Sum(N371)) as N371,Convert(int, Sum(N381)) as N381,Convert(int, Sum(N391)) as N391,
	Convert(decimal(18,2), Sum(N401)) as N401,Convert(int, Sum(N411)) as N411,Convert(int, Sum(N421)) as N421,Convert(decimal(18,2), Sum(N431)) as N431
	from 
(

 select TS.name,TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID, N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    from TSubmission683B TSU
                                                                    inner join  
																(
																  SELECT SubmissionID,N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431
                                                                    FROM
																  (  
                                                                   select SubmissionId, 'N'+ replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') as  Formcellid,CellValue
                                                                    from TSubmissionData683B
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission683B
		                                                                    where ForCYMonth=$EM$ and StatusID='P' and ProgramId='WIC-FMNP'
                                                                    )  TSFA
                                                                    inner join
                                                                    (
                                                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                            from 
                                                                            (
                                                                            select SubmissionID,forcymonth, AgencyID,
                                                                            case 
                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                            from TSubmission683B
                                                                            where ForCYMonth=$EM$ and StatusID='P' and programid='WIC-FMNP'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$EM$
	                                                                    ) and  replace(Substring(FormcellId,12,LEN(formcellid)-10),'.','') 
																		in ('7A','7B','7C','8A','8B','8C','9A','9B','9C','10A','10B','10C','11A','11B','11C','12A','12B','12C','13A','13B','13C','14A','14B','14C',
																			'15A','15B','15C','16A','16B','16C','17A','17B','17C','18aa','18ab','18ac','18ba','18bb','18bc','18ca','18cb','18cc',
																			'19A','19B','19C','20A','20B','20C','21A','21B','21C','231','241','251','261','271','281','291','301','311','321','331',
																			'341','351','361','371','381','391','401','411','421','431')
																		) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N7A,N7B,N7C,N8A,N8B,N8C,N9A,N9B,N9C,N10A,N10B,N10C,N11A,N11B,N11C,N12A,N12B,N12C,N13A,N13B,N13C,N14A,N14B,N14C,N15A,N15B,N15C,N16A,N16B,N16C,N17A,N17B,N17C,
N18aa,N18ab,N18ac,N18ba,N18bb,N18bc,N18ca,N18cb,N18cc,N19A,N19B,N19C,N20A,N20B,N20C,N21A,N21B,N21C,N231,N241,N251,N261,N271,N281,N291,N301,N311,N321,N331,N341,N351,
N361,N371,N381,N391,N401,N411,N421, N431)) AS PivotTable
																	  ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId 
																	
		) as Temp
	) as temp1
	on A.name=temp1.Name
		 
order by RegionID, StateID, AgencyID
            ");

            /**
            * Location: US 
             */
            if (location == "0")
            {
                sqlDataTextRowCount.Replace("$LO$", "");
                sqlDataTextRowCount.Replace("$LO1$", "");
                sqlDataTextRowCount.Replace("$EM$", EndForCYMonth.ToString());
                
            }
                /*
                 * Location: Region
                 * */
            else if (Convert.ToInt32(location) < 0)
            {
                sqlDataTextRowCount.Replace("$LO$", "  where TS.RegionId = " + location.ToString());
                sqlDataTextRowCount.Replace("$LO1$", "  where TS.RegionId = " + location.ToString());
                sqlDataTextRowCount.Replace("$EM$", EndForCYMonth.ToString());
             }
            /*
             * Location: State
             */
            else if (Convert.ToInt32(location) > 0)
            {
                
                sqlDataTextRowCount.Replace("$LO$", "  where TS.StateId = " + location.ToString());
                sqlDataTextRowCount.Replace("$LO1$", "  Where TS.RegionID=" + GetRegion(location).ToString());
                sqlDataTextRowCount.Replace("$EM$", EndForCYMonth.ToString());
                
            }

            DataSet ds = SqlAccess.ExecuteDataset(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, sqlDataTextRowCount.ToString());
            int rowCount = ds.Tables[0].Rows.Count;
            ws.Name = ds.Tables[0].Rows[0][0].ToString();
            //determine how many worksheets we will have
            //Copy worksheets from the template 
            for (int i = 0; i < rowCount-1; i++)
            {
                wb.Worksheets.CopySheet(ws, i + 1, ds.Tables[0].Rows[i + 1][0].ToString());
            }
            //populate the data to each worksheet
            for (int i = 0; i < rowCount; i++)
            {
                Worksheet iws = wb.Worksheets[i];
                DataRow dR=ds.Tables[0].Rows[i];
                iws.Cells[2, 0].Value = dR[1].ToString();

                //LOC #
                if (dR[5] != DBNull.Value)
                {
                    iws.Cells[3, 0].Value = "LOC#:" + dR[5];
                }
                else
                {
                    iws.Cells[3, 0].Value = "LOC#:";
                }
                //State Agency Code
                if (dR[4] != DBNull.Value)
                {
                    iws.Cells[4, 0].Value = "STATE AGENCY 7-DIGIT CODE:" + dR[4].ToString();
                }
                else
                {
                    iws.Cells[4, 0].Value = "STATE AGENCY 7-DIGIT CODE:";
                }
                //Formula Grant (Food)
                //formcellid: 7.A
                if (dR["N7A"] != DBNull.Value)
                {
                    iws.Cells[7, 6].Value = dR["N7A"];
                }
                //Formula Grant (Admin)
                //formcellid: 7.B
                if (dR["N7B"] != DBNull.Value)
                {
                    iws.Cells[7, 8].Value = dR["N7B"];
                }
                //Formula Grant (Total)
                //formcellid: 7.C
                if (dR["N7C"] != DBNull.Value)
                {
                    iws.Cells[7, 10].Value = dR["N7C"];
                }
                //Backspend to Prior Year (Food)
                //formcellid: 8.A
                if (dR["N8A"] != DBNull.Value)
                {
                    iws.Cells[8, 6].Value = dR["N8A"];
                }
                //Backspend to Prior Year (Admin)
                //formcellid: 8.B
                if (dR["N8B"] != DBNull.Value)
                {
                    iws.Cells[8, 8].Value = dR["N8B"];
                }
                //Backspend to Prior Year  (Total)
                //formcellid: 8.C
                if (dR["N8C"] != DBNull.Value)
                {
                    iws.Cells[8, 10].Value = dR["N8C"];
                }

                //Subtotal (1+2)  (Food)
                //formcellid: 9.A
                if (dR["N9A"] != DBNull.Value)
                {
                    iws.Cells[9, 6].Value = dR["N9A"];
                }
                //Subtotal (1+2)  (Admin)
                //formcellid: 9.B
                if (dR["N9B"] != DBNull.Value)
                {
                    iws.Cells[9, 8].Value = dR["N9B"];
                }
                //Subtotal (1+2) (Total)
                //formcellid: 9.C
                if (dR["N9C"] != DBNull.Value)
                {
                    iws.Cells[9, 10].Value = dR["N9C"];
                }
                //Gross Outlays & Unliq. Oblig. For Report Year (Food)
                //formcellid: 10.A
                if (dR["N10A"] != DBNull.Value)
                {
                    iws.Cells[10, 6].Value = dR["N10A"];
                }

                //Gross Outlays & Unliq. Oblig. For Report Year (Admin)
                //formcellid: 10.B
                if (dR["N10B"] != DBNull.Value)
                {
                    iws.Cells[10, 8].Value = dR["N10B"];
                }
                //Gross Outlays & Unliq. Oblig. For Report Year (Total)
                //formcellid: 10.C
                if (dR["N10C"] != DBNull.Value)
                {
                    iws.Cells[10, 10].Value = dR["N10C"];
                }
                //Program Income (Food)
                //formcellid: 11.A

                if (dR["N11A"] != DBNull.Value)
                {
                    iws.Cells[11, 6].Value = dR["N11A"];
                }
                //Program Income (Admin)
                //formcellid: 11.B
                if (dR["N11B"] != DBNull.Value)
                {
                    iws.Cells[11, 8].Value = dR["N11B"];
                }
                //Program Income (Total)
                //formcellid: 11.C
                if (dR["N11C"] != DBNull.Value)
                {
                    iws.Cells[11, 10].Value = dR["N11C"];
                }
                //Net Outlays & Unliq. Obliq. (6-7) (Food)
                //formcellid: 12.A
                if (dR["N12A"] != DBNull.Value)
                {
                    iws.Cells[12, 6].Value = dR["N12A"];
                }
                //Net Outlays & Unliq. Obliq. (6-7) (Admin)
                //formcellid: 12.B
                if (dR["N12B"] != DBNull.Value)
                {
                    iws.Cells[12, 8].Value = dR["N12B"];
                }
                //Net Outlays & Unliq. Obliq. (6-7) (Total)
                //formcellid: 12.C
                if (dR["N12C"] != DBNull.Value)
                {
                    iws.Cells[12, 10].Value = dR["N12C"];
                }

                // Recipient's share of Net outlays & Unliq. Oblig. (Food)
                //formcellid: 13.A
                if (dR["N13A"] != DBNull.Value)
                {
                    iws.Cells[13, 6].Value = dR["N13A"];
                }
                // Recipient's share of Net outlays & Unliq. Oblig. (Admin)
                //formcellid: 13.B
                if (dR["N13B"] != DBNull.Value)
                {
                    iws.Cells[13, 8].Value = dR["N13B"];
                }
                // Recipient's share of Net outlays & Unliq. Oblig. (Total)
                //formcellid: 13.C
                if (dR["N13C"] != DBNull.Value)
                {
                    iws.Cells[13, 10].Value = dR["N13C"];
                }
                //Fed. Program outlays & Unliq. Oblig. (6-7) (Food)
                //formcellid: 14.A
                if (dR["N14A"] != DBNull.Value)
                {
                    iws.Cells[14, 6].Value = dR["N14A"];
                }
                //Fed. Program outlays & Unliq. Oblig. (6-7) (Admin)
                //formcellid: 14.B
                if (dR["N14B"] != DBNull.Value)
                {
                    iws.Cells[14, 8].Value = dR["N14B"];
                }
                //Fed. Program outlays & Unliq. Oblig. (6-7) (Total)
                //formcellid: 14.C
                if (dR["N14C"] != DBNull.Value)
                {
                    iws.Cells[14, 10].Value = dR["N14C"];
                }
                //Balance (3-8) (Food)
                //formcellid: 15.A
                if (dR["N15A"] != DBNull.Value)
                {
                    iws.Cells[15, 6].Value = dR["N15A"];
                }
                //Balance (3-8) (Admin)
                //formcellid: 15.B
                if (dR["N15B"] != DBNull.Value)
                {
                    iws.Cells[15, 8].Value = dR["N15B"];
                }
                //Balance (3-8) (Total)
                //formcellid: 15.C
                if (dR["N15C"] != DBNull.Value)
                {
                    iws.Cells[15, 10].Value = dR["N15C"];
                }
                // Backspend from following year (Food)
                //formcellid: 16.A
                if (dR["N16A"] != DBNull.Value)
                {
                    iws.Cells[16, 6].Value = dR["N16A"];
                }
                // Backspend from following year (Admin)
                //formcellid: 16.B
                if (dR["N16B"] != DBNull.Value)
                {
                    iws.Cells[16, 8].Value = dR["N16B"];
                }
                // Backspend from following year (Total)
                //formcellid: 16.C
                if (dR["N16C"] != DBNull.Value)
                {
                    iws.Cells[16, 10].Value = dR["N16C"];
                }
                //Results of Report Year Program Operations (9+10) (Food)
                //formcellid: 17.A
                if (dR["N17A"] != DBNull.Value)
                {
                    iws.Cells[17, 6].Value = dR["N17A"];
                }
                //Results of Report Year Program Operations (9+10) (Admin)
                //formcellid: 17.B
                if (dR["N17B"] != DBNull.Value)
                {
                    iws.Cells[17, 8].Value = dR["N17B"];
                }
                //Results of Report Year Program Operations (9+10) (Total)
                //formcellid: 17.c
                if (dR["N17C"] != DBNull.Value)
                {
                    iws.Cells[17, 10].Value = dR["N17C"];
                }
                //Fed outlays against the Formula grant:(a. For Report Year outlays) (Food)
                //formcellid: 18a.a
                if (dR["N18aa"] != DBNull.Value)
                {
                    iws.Cells[21, 6].Value = dR["N18aa"];
                }
                //Fed outlays against the Formula grant:(a. For Report Year outlays) (Admin)
                //formcellid: 18a.b
                if (dR["N18ab"] != DBNull.Value)
                {
                    iws.Cells[21, 8].Value = dR["N18ab"];
                }
                //Fed outlays against the Formula grant:(a. For Report Year outlays) (Total)
                //formcellid: 18a.c
                if (dR["N18ac"] != DBNull.Value)
                {
                    iws.Cells[21, 10].Value = dR["N18ac"];
                }
                //Fed outlays against the Formula grant:(b. For Outlays of Prior Year (Backspent)) (Food)
                //formcellid: 18b.a
                if (dR["N18ba"] != DBNull.Value)
                {
                    iws.Cells[22, 6].Value = dR["N18ba"];
                }
                //Fed outlays against the Formula grant:(b. For Outlays of Prior Year (Backspent)) (Admin)
                //formcellid: 18b.b
                if (dR["N18bb"] != DBNull.Value)
                {
                    iws.Cells[22, 8].Value = dR["N18bb"];
                }
                //Fed outlays against the Formula grant:(b. For Outlays of Prior Year (Backspent)) (Total)
                //formcellid: 18b.c
                if (dR["N18bc"] != DBNull.Value)
                {
                    iws.Cells[22, 10].Value = dR["N18bc"];
                }
                //Fed outlays against the Formula grant:(c. Total Federal Outlays (12a + 12b)) (Food)
                //formcellid: 18c.a
                if (dR["N18ca"] != DBNull.Value)
                {
                    iws.Cells[23, 6].Value = dR["N18ca"];
                }
                //Fed outlays against the Formula grant:(c. Total Federal Outlays (12a + 12b)) (Admin)
                //formcellid: 18c.b
                if (dR["N18cb"] != DBNull.Value)
                {
                    iws.Cells[23, 8].Value = dR["N18cb"];
                }
                //Fed outlays against the Formula grant:(c. Total Federal Outlays (12a + 12b)) (Total)
                //formcellid: 18C.c
                if (dR["N18cc"] != DBNull.Value)
                {
                    iws.Cells[23, 10].Value = dR["N18cc"];
                }
                // Fed unliq. Oblig. Against the Formula grant (Food)
                //formcellid: 19.A
                if (dR["N19A"] != DBNull.Value)
                {
                    iws.Cells[24, 6].Value = dR["N19A"];
                }
                // Fed unliq. Oblig. Against the Formula grant (Admin)
                //formcellid: 19.B
                if (dR["N19B"] != DBNull.Value)
                {
                    iws.Cells[24, 8].Value = dR["N19B"];
                }
                 //Fed unliq. Oblig. Against the Formula grant (total)
                //formcellid: 19.C
                if (dR["N19C"] != DBNull.Value)
                {
                    iws.Cells[24, 10].Value = dR["N19C"];
                }
                //Fed outlays and unliq. Oblig. (12c + 13) (Food)
                //formcellid: 20.A
                if (dR["N20A"] != DBNull.Value)
                {
                    iws.Cells[25, 6].Value = dR["N20A"];
                }
                //Fed outlays and unliq. Oblig. (12c + 13) (Admin)
                //formcellid: 20.B
                if (dR["N20B"] != DBNull.Value)
                {
                    iws.Cells[25, 8].Value = dR["N20B"];
                }
                //Fed outlays and unliq. Oblig. (12c + 13) (Total)
                //formcellid: 20.C
                if (dR["N20C"] != DBNull.Value)
                {
                    iws.Cells[25, 10].Value = dR["N20C"];
                }
                //Fed funds to be recovered (1 - 14) (Food)
                //formcellid: 21.A
                if (dR["N21A"] != DBNull.Value)
                {
                    iws.Cells[26, 6].Value = dR["N21A"];
                }
                //Fed funds to be recovered (1 - 14) (Admin)
                ////formcellid: 21.B
                if (dR["N21B"] != DBNull.Value)
                {
                    iws.Cells[26, 8].Value = dR["N21B"];
                }
                //Fed funds to be recovered (1 - 14) (Total)
                //formcellid: 21.C
                if (dR["N21C"] != DBNull.Value)
                {
                    iws.Cells[26, 10].Value = dR["N21C"];
                }
                //Indirect Expense Type of Rate
                //formcellid: 22A.1
                if (dR["N22A1"] != DBNull.Value)
                {
                    if(dR["N22A1"].ToString().Equals("1"))
                    {
                        iws.Cells[27, 4].Value = "a. Type of rate (check appropriate box):" + Environment.NewLine + "_X_ Provisional      __ Predetermined     __ Final     __ Fixed";   
                     }
                    if (dR["N22A1"].ToString().Equals("2"))
                    {
                        iws.Cells[27, 4].Value = "a. Type of rate (check appropriate box):" + Environment.NewLine + "__ Provisional      _X_ Predetermined     __ Final     __ Fixed";
                    }
                    if (dR["N22A1"].ToString().Equals("3"))
                    {
                        iws.Cells[27, 4].Value = "a. Type of rate (check appropriate box):" + Environment.NewLine + "__ Provisional      __ Predetermined     _X_ Final     __ Fixed ";
                    }
                    if (dR["N22A1"].ToString().Equals("4"))
                    {
                        iws.Cells[27, 4].Value = "a. Type of rate (check appropriate box):" + Environment.NewLine + "__ Provisional      __ Predetermined     __ Final     _X_ Fixed";
                    }
                }
                //CR 2311
                //Indirect Expense Rate
                //formcellid: 22B.1
                if (dR["N22B1"] != DBNull.Value)
                {
                    iws.Cells[28, 4].Value = dR["N22B1"];
                }
                //Indirect Expense Base
                //formcellid: 22C.1
                if (dR["N22C1"] != DBNull.Value)
                {
                    iws.Cells[28, 6].Value = dR["N22C1"];
                }
                //Indirect Expense Total Amount
                //formcellid: 22D.1
                if (dR["N22D1"] != DBNull.Value)
                {
                    iws.Cells[28, 8].Value = dR["N22D1"];
                }
                //Indirect Expense Federal Share
                //formcellid: 22E.1
                if (dR["N22E1"] != DBNull.Value)
                {
                    iws.Cells[28, 10].Value = dR["N22E1"];
                }

                //WIC Recipients Pregnant Women
                //formcellid: 23.1
                if (dR["N231"] != DBNull.Value)
                {
                    iws.Cells[31, 6].Value = dR["N231"];
                }
                //WIC Recipients Breastfeeding Women
                //formcellid: 24.1
                if (dR["N241"] != DBNull.Value)
                {
                    iws.Cells[32, 6].Value = dR["N241"];
                }
                //WIC Recipients Postpartum Women
                //formcellid: 25.1
                if (dR["N251"] != DBNull.Value)
                {
                    iws.Cells[33, 6].Value = dR["N251"];
                }
                //WIC Recipients Infants
                //formcellid: 26.1
                if (dR["N261"] != DBNull.Value)
                {
                    iws.Cells[34, 6].Value = dR["N261"];
                }
                //WIC Recipients Children
                //formcellid: 27.1
                if (dR["N271"] != DBNull.Value)
                {
                    iws.Cells[35, 6].Value = dR["N271"];
                }
                //WIC Recipients Total WIC Recipients (line 17 thru 21)
                //formcellid: 28.1
                if (dR["N281"] != DBNull.Value)
                {
                    iws.Cells[36, 6].Value = dR["N281"];
                }
                //WIC Recipients HouseHolds
                //formcellid: 29.1
                if (dR["N291"] != DBNull.Value)
                {
                    iws.Cells[37, 6].Value = dR["N291"];
                }
                //Non-WIC Recipients Children
                //formcellid: 30.1
                if (dR["N301"] != DBNull.Value)
                {
                    iws.Cells[39, 6].Value = dR["N301"];
                }
                //Non-WIC Recipients  Elderly
                //formcellid: 31.1
                if (dR["N311"] != DBNull.Value)
                {
                    iws.Cells[40, 6].Value = dR["N311"];
                }
                //Non-WIC Recipients  Other
                //formcellid: 32.1
                if (dR["N321"] != DBNull.Value)
                {
                    iws.Cells[41, 6].Value = dR["N321"];
                }
                //Non-WIC Recipients Total Non-WIC Recipients 
                //formcellid: 33.1
                if (dR["N331"] != DBNull.Value)
                {
                    iws.Cells[42, 6].Value = dR["N331"];
                }
                //Non-WIC Recipients Total Number of Recipients (WIC and NON-WIC) 
                //formcellid: 34.1
                if (dR["N341"] != DBNull.Value)
                {
                    iws.Cells[45, 6].Value = dR["N341"];
                }
                //Authorized Vendors Number of Authorized Farmers 
                //formcellid: 35.1
                if (dR["N351"] != DBNull.Value)
                {
                    iws.Cells[50, 6].Value = dR["N351"];
                }
                //Authorized Vendors  Number of Authorized Farmers Markets 
                //formcellid: 36.1
                if (dR["N361"] != DBNull.Value)
                {
                    iws.Cells[51, 6].Value = dR["N361"];
                }
                //Authorized Vendors Number of Authorized Farm or Roadside Stands
                //formcellid: 37.1
                if (dR["N371"] != DBNull.Value)
                {
                    iws.Cells[52, 6].Value = dR["N371"];
                }
                //Total Number and Value of Coupons Issued and Redeemed (Federal and Non-Federal)
                //Total Number of Coupons Issued
                //formcellid: 38.1+39.1
                if (dR["N389"] != DBNull.Value)
                {
                    iws.Cells[56, 6].Value = dR["N389"];
                }
                //Total Number and Value of Coupons Issued and Redeemed (Federal and Non-Federal)
                //Total number of Coupons Redeemed
                //formcellid: 41.1 + 42.1
                if (dR["N412"] != DBNull.Value)
                {
                    iws.Cells[57, 6].Value = dR["N412"];
                }
                //Total Number and Value of Coupons Issued and Redeemed (Federal and Non-Federal)
                //Total Value of Coupons Issued
                //formcellid: 40.1
                if (dR["N401"] != DBNull.Value)
                {
                    iws.Cells[58, 6].Value = dR["N401"];
                }
                //Total Number and Value of Coupons Issued and Redeemed (Federal and Non-Federal)
                //Total Value of Coupons Redeemed 
                //formcellid: 43.1
                if (dR["N431"] != DBNull.Value)
                {
                    iws.Cells[59, 6].Value = dR["N431"];
                }
                //Total Number and Value of Coupons Issued and Redeemed (Federal and Non-Federal)
                //Redemption Rate=Total value of Coupons Redeemed/ Total value of Coupons Issued
                if (dR["N432"] != DBNull.Value)
                {
                    iws.Cells[60, 6].Value = dR["N432"];
                }
            }
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(xla, wb);
            xlt2.Process();
            return xlt2;

        }
       
        /*
         * Get the selected time period
         */
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            year = timeIn[0].Substring(0, 4);
            BeginForCYMonth = (Convert.ToInt32(year)-1) * 100 + 10;
            EndForCYMonth = Convert.ToInt32(year) * 100 + 9;
        }

        protected override void GetLocationList()
        {

        }
    }
}