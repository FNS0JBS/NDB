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
    public class NdbOfficeWriterNDBRpt640B:NdbOfficeWriterReport
    {
        //define selected year and forCYMonth
        string year;
        protected int CyMonthStart;
        protected int CyMonthEnd;
        protected string locationId;
        

        public NdbOfficeWriterNDBRpt640B()
        {
            this.ReportName = "NDBRpt640B";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt640B.xlsx";         
            string strSqlDataTextRowCount = string.Empty;
          //define a query to retrieve the information required in the form 742 Report 
            StringBuilder sqlDataTextRowCount = new StringBuilder(@"SELECT TS.RegionID, TS.StateID, TR.shortName AS Name, TS.Shortname, TA.agencyid, TBA.C00, TBA.C01,TBA.C02, TBA.C03, TBA.C04,TBA.C05, 
               TBB.C000,TBB.C001,TBB.C002,TBB.C003,TBB.C004,TBB.C005, TBB.C006,TBB.C007, TBB.C008, TBB.C009,
	           TBB.C010,TBB.C011,TBB.C012,TBB.C013,TBB.C014, TBB.C015,TBB.C016,TBB.C017,TBB.C018,TBB.C019,
	           TBB.C020,TBB.C021,TBB.C022,TBB.C023,TBB.C024, TBB.C025,TBB.C026,TBB.C027,TBB.C028,TBB.C029,
	           TBB.C030,TBB.C031,TBB.C032,TBB.C033,TBB.C034, TBB.C035,TBB.C036,TBB.C037,TBB.C038,TBB.C039,
	           TBB.C040,TBB.C041,TBB.C042,TBB.C043,TBB.C044, TBB.C045,TBB.C046,TBB.C047,TBB.C048,TBB.C049,
	           TBB.C050,TBB.C051,TBB.C052,TBB.C053,TBB.C054, TBB.C055,TBB.C056,TBB.C057,TBB.C058,TBB.C059,
	           TBB.C060,TBB.C061,TBB.C062,TBB.C063,TBB.C064, TBB.C065,TBB.C066,TBB.C067,TBB.C068,TBB.C069,
	           TBB.C070,TBB.C071,TBB.C072,TBB.C073,TBB.C074, TBB.C075,TBB.C076,TBB.C077,TBB.C078,TBB.C079,
	           TBB.C080,TBB.C081,TBB.C082,TBB.C083,TBB.C084, TBB.C085,TBB.C086,TBB.C087,TBB.C088,TBB.C089,
	           TBB.C090,TBB.C091,TBB.C092,TBB.C093,TBB.C094, TBB.C095,TBB.C096,TBB.C097,TBB.C098,TBB.C099,
	           TBB.C100,TBB.C101,TBB.C102,TBB.C103,TBB.C104, TBB.C105,TBB.C106,TBB.C107,TBB.C108,TBB.C109,
	           TBB.C110,TBB.C111,TBB.C112,TBB.C113,TBB.C114, TBB.C115,TBB.C116,TBB.C117,TBB.C118,TBB.C119,
	           TBB.C120,TBB.C121,TBB.C122,TBB.C123,TBB.C124, TBB.C125,TBB.C126,TBB.C127
        FROM  dbo.TBuffer640B TBB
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
                    where ForCYMonth BETWEEN $SM$ AND $EM$ and statusID='P'
                    ) as A
                        group by AgencyID, forCymonth
                        ) as B
                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth BETWEEN $SM$ AND $EM$
                 ) TSub
        ON TBB.SubmissionId=TSub.SubmissionId
        INNER JOIN d2I..TAgency TA 
        ON TA.Agencyid=TSub.AgencyId
        INNER JOIN d2I..TState TS
        ON TS.StateId=TA.StateId
        INNER JOIN d2I..TRegion TR
        ON TR.regionid=TS.Regionid 
        INNER JOIN dbo.TBuffer640A TBA
        ON TBA.SubmissionId=TBB.SubmissionId AND TBA.C00=TBB.C000
        order by TS.RegionId, TA.Agencyid  
                                      ");

            sqlDataTextRowCount.Replace("$SM$", CyMonthStart.ToString());
            sqlDataTextRowCount.Replace("$EM$", CyMonthEnd.ToString());
            //locationId = LocationIn.Replace(",", "");
            locationId = "0";
            if (Convert.ToInt32(locationId) == 0)	//US 
            {
                sqlDataTextRowCount.Replace("$StateWhere$", "");
                sqlDataTextRowCount.Replace("$RegionWhere$", "");

            }
            else if (Convert.ToInt32(locationId) < 0)	//Region
            {
                sqlDataTextRowCount.Replace("$StateWhere$", "");
                sqlDataTextRowCount.Replace("$RegionWhere$", " and TR.REGIONID =" + locationId);

            }
            else
            {
                sqlDataTextRowCount.Replace("$StateWhere$", " and TA.StateId =" + locationId);
                sqlDataTextRowCount.Replace("$RegionWhere$", "");
            }
			    

             strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

              
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            xlt.Open(templatePath);
            //binding the values to Rpt640B
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            xlt.BindData(dsDataTextRow, "Rpt640B", xlt.CreateDataBindingProperties());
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