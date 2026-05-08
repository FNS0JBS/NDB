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

//CR2060

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt640A:NdbOfficeWriterReport
    {
        //define selected year and forCYMonth
        string year;
        protected int CyMonthStart;
        protected int CyMonthEnd;
        protected string locationId;
        
        

        public NdbOfficeWriterNDBRpt640A()
        {
            this.ReportName = "NDBRpt640A";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt640A.xlsx";        
            string strSqlDataTextRowCount = string.Empty;
          //define a query to retrieve the information required in the form 742 Report 
            StringBuilder sqlDataTextRowCount = new StringBuilder(@"SELECT TS.RegionID, TS.StateID, TR.shortName as Name,TS.Shortname, TA.agencyid, TBA.C00, TBA.C01,TBA.C02, TBA.C03, TBA.C04,C.SiteNumber,TBA.C05,  TBA.C06,
       TBA.C07,TBA.C08,TBA.C09, TBA.C10,TBA.C11,TBA.C12,TBA.C13,TBA.C14,TBA.C15,TBA.C16,TBA.C17,TBA.C18,
	   TBA.C19,TBA.C20,TBA.C21,TBA.C22,TBA.C23,TBA.C24,TBA.C25,TBA.C26,TBA.C27,TBA.C28,TBA.C29,TBA.C30,
	   TBA.C31,TBA.C32,TBA.C33,TBA.C34,TBA.C35,TBA.C36
FROM TBuffer640A TBA
INNER JOIN 
 ( select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
			where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select  AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth, TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid $RegionWhere$
            where ForCYMonth  BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
             group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth  BETWEEN $SM$ AND $EM$
         ) TSub
ON TBA.SubmissionId=TSub.SubmissionId
INNER JOIN TAgency TA 
ON TA.Agencyid=TSub.AgencyId
INNER JOIN TState TS
ON TS.StateId=TA.StateId 
INNER JOIN TRegion TR
ON TR.regionid=TS.Regionid 
INNER JOIN 
(
SELECT A.SiteNumber,A.C00,A.C01,A.SubmissionID
FROM 
(SELECT COUNT(TBB.C000) AS SiteNumber, TBA.C00 AS C00, TBA.C01 AS C01,TBB.SubmissionId AS SubmissionID
FROM dbo.TBuffer640B TBB
INNER JOIN dbo.TBuffer640A TBA
ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
GROUP BY TBB.SubmissionID,TBA.C00, TBA.C01
) A

INNER join
(select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
			where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select  AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth, TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid $RegionWhere$
            where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
                group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
	) B
	ON A.SubmissionId=B.SubmissionId
   ) C

  ON C.SubmissionId=TBA.SubmissionId AND C.C00=TBA.C00

  UNION 

  SELECT TS.RegionID, TS.StateID, TR.ShortName as Name,TS.Shortname+ ' Total',9999000000,convert(varchar(200),COUNT(C00)), null,NULL,NULL,null,SUM(SiteNumber),null,  null,
       null,null,null, null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null
FROM dbo.TSubmission640 TS64
INNER JOIN TAgency TA 
ON TA.Agencyid=TS64.AgencyId
INNER JOIN TState TS
ON TS.StateId=TA.StateId
INNER JOIN TRegion TR
ON TR.regionid=TS.Regionid 
INNER JOIN 
(
SELECT A.SiteNumber,A.C00,A.C01,A.SubmissionID
FROM 
(SELECT COUNT(TBB.C000) AS SiteNumber, TBA.C00 AS C00, TBA.C01 AS C01,TBB.SubmissionId AS SubmissionID
FROM dbo.TBuffer640B TBB
INNER JOIN dbo.TBuffer640A TBA
ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
GROUP BY TBB.SubmissionID,TBA.C00, TBA.C01
) A

INNER join
(select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
			where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select  AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth, TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid $RegionWhere$
            where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
                group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
	) B
	ON A.SubmissionId=B.SubmissionId
	) C
	ON C.SubmissionId=TS64.SubmissionId
	GROUP BY TS.RegionID, TS.StateID,TR.shortName,TS.Shortname
	
	

                                      ");
            

               
               // locationId = LocationIn.Replace(",", "");
            locationId = "0";
                if (Convert.ToInt32(locationId) == 0)	//US 
                {
                    sqlDataTextRowCount.Append(@" UNION 

  SELECT TS.RegionID, 97, TR.ShortName as Name,TR.Shortname+ ' Total',9999999999,convert(varchar(200),COUNT(C00)), null,NULL,NULL,null,SUM(SiteNumber),null,  null,
       null,null,null, null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null
FROM dbo.TSubmission640 TS64
INNER JOIN TAgency TA 
ON TA.Agencyid=TS64.AgencyId
INNER JOIN TState TS
ON TS.StateId=TA.StateId
INNER JOIN TRegion TR
ON TR.regionid=TS.Regionid 
INNER JOIN 
(
SELECT A.SiteNumber,A.C00,A.C01,A.SubmissionID
FROM 
(SELECT COUNT(TBB.C000) AS SiteNumber, TBA.C00 AS C00, TBA.C01 AS C01,TBB.SubmissionId AS SubmissionID
FROM dbo.TBuffer640B TBB
INNER JOIN dbo.TBuffer640A TBA
ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
GROUP BY TBB.SubmissionID,TBA.C00, TBA.C01
) A

INNER join
(select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
        where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth,  TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid $RegionWhere$
            where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
                group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
	) B
	ON A.SubmissionId=B.SubmissionId
	) C
	ON C.SubmissionId=TS64.SubmissionId
	GROUP BY TS.RegionID,TR.shortname

    UNION 

  SELECT 0 AS RegionId, 99, 'US' as Name,'US Total',9999999999,convert(varchar(200),COUNT(C00)), null,NULL,NULL,null,SUM(SiteNumber),null,  null,
       null,null,null, null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null
FROM dbo.TSubmission640 TS64
INNER JOIN TAgency TA 
ON TA.Agencyid=TS64.AgencyId
INNER JOIN TState TS
ON TS.StateId=TA.StateId
INNER JOIN TRegion TR
ON TR.regionid=TS.Regionid 
INNER JOIN 
(
SELECT A.SiteNumber,A.C00,A.C01,B.SubmissionID
FROM 
(SELECT COUNT(TBB.C000) AS SiteNumber, TBA.C00 AS C00, TBA.C01 AS C01,TBB.SubmissionId AS SubmissionID
FROM dbo.TBuffer640B TBB
INNER JOIN dbo.TBuffer640A TBA
ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
GROUP BY TBB.SubmissionID,TBA.C00, TBA.C01
) A

INNER join
(select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
        where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth,  TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId  $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid  $RegionWhere$
            where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
                group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
	) B
	ON A.SubmissionId=B.SubmissionId
	) C
	ON C.SubmissionId=TS64.SubmissionId
    order by RegionId, StateId,Agencyid, shortName  
                       ");
                    sqlDataTextRowCount.Replace("$StateWhere$", "");
                    sqlDataTextRowCount.Replace("$RegionWhere$", "");

                }
                else if (Convert.ToInt32(locationId) < 0)	//Region
                {
                    sqlDataTextRowCount.Append(@"  UNION 

  SELECT TS.RegionID, 97, TR.ShortName as Name,TR.Shortname+ ' Total',9999999999,convert(varchar(200),COUNT(C00)), null,NULL,NULL,null,SUM(SiteNumber),null,  null,
       null,null,null, null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null,null,null,null,null,null,null,
	   null,null,null,null,null,null
FROM dbo.TSubmission640 TS64
INNER JOIN TAgency TA 
ON TA.Agencyid=TS64.AgencyId
INNER JOIN TState TS
ON TS.StateId=TA.StateId
INNER JOIN TRegion TR
ON TR.regionid=TS.Regionid 
INNER JOIN 
(
SELECT A.SiteNumber,A.C00,A.C01,B.SubmissionID
FROM 
(SELECT COUNT(TBB.C000) AS SiteNumber, TBA.C00 AS C00, TBA.C01 AS C01,TBB.SubmissionId AS SubmissionID
FROM dbo.TBuffer640B TBB
INNER JOIN dbo.TBuffer640A TBA
ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
GROUP BY TBB.SubmissionID,TBA.C00, TBA.C01
) A

INNER join
(select TSFA.SubmissionID,TSFA.AgencyId
   from 
     (SELECT SubmissionID, ForCyMonth,AgencyID,
		case 
		when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
		else (ONCYMONTH*10 + REVISION) end as weight
		from TSubmission640
        where ForCYMonth  BETWEEN $SM$ AND $EM$ AND StatusId='p'
       )  TSFA
    inner join
    (
            select AgencyID, forCYmonth, MAX(weight) as weight
            from 
            (
            select SubmissionID,forcymonth,  TSub.AgencyID,
            case 
                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                else (ONCYMONTH*10 + REVISION) end as weight
            from TSubmission640 TSub
            INNER JOIN TAgency TA 
            ON TA.Agencyid=TSub.AgencyId
            INNER JOIN TState TS
            ON TS.StateId=TA.StateId $StateWhere$
            INNER JOIN TRegion TR
            ON TR.regionid=TS.Regionid $RegionWhere$
            where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
            ) as A
                group by AgencyID, forCymonth
                ) as B
                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
	) B
	ON A.SubmissionId=B.SubmissionId
	) C
	ON C.SubmissionId=TS64.SubmissionId
	GROUP BY TS.RegionID,TR.shortname
    order by RegionId, StateId,Agencyid, shortName 
  ");

                    sqlDataTextRowCount.Replace("$StateWhere$", "");
                    sqlDataTextRowCount.Replace("$RegionWhere$", " and TR.REGIONID =" + locationId);

                }
                else
                {
                    sqlDataTextRowCount.Replace("$StateWhere$"," and TA.StateId =" + locationId);
                    sqlDataTextRowCount.Replace("$RegionWhere$", "");
                }

                sqlDataTextRowCount.Replace("$SM$", CyMonthStart.ToString());
                sqlDataTextRowCount.Replace("$EM$", CyMonthEnd.ToString());

                strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

              
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            xlt.Open(templatePath);
            //binding the values to Rpt640A
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            xlt.BindData(dsDataTextRow, "Rpt640A", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            return xlt;
        }
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            //get the selected year and forCYMonth
            year = timeIn[0].Substring(0, 4);
            CyMonthEnd = Convert.ToInt32(year) * 100 + 9;
            CyMonthStart = (Convert.ToInt32(year) - 1) * 100 + 10;

        }

        protected override void GetLocationList()
        {
           
        }
    }
}