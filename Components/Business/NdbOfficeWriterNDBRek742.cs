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
    public class NdbOfficeWriterNDBRek742:NdbOfficeWriterReport
    {
        string year;
        protected int EndForCYMonth;
        protected int BeginForCYMonth;
        

        public NdbOfficeWriterNDBRek742()
        {
            this.ReportName = "NDBRek742";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Remarks742.xlsx";
            string strSqlDataTextRowCount = string.Empty;
            string strLoc=string.Empty;
            // strLoc = " and RegionID=-7";
            //strLoc = " and TS.StateID=25";
            string location = this.LocationIn.Split(new Char[] { ',' })[0];
            if(location.Equals("X"))
            {
            strLoc = "";
            }
            else if(Convert.ToInt32(location)<0)
            {
                strLoc=" and RegionID=" +location;
            }
            else if(Convert.ToInt32(location)>0)
            {
                  strLoc=" and TS.StateID=" +location;
            }

            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select TR.RegionID, TS.StateId,TS.name, TA.AgencyID,TSU.Note,TR.Name,TSU.Forcymonth, TSU.Revision  
                                                                  from TSubmission742 TSU
                                                                  inner join TAgency  TA
                                                                  on TA.AgencyId=TSU.AgencyId 
                                                                  inner join TState TS 
                                                                  on TS.StateId=TA.StateId $Loc$
                                                                  inner join TRegion TR
                                                                  on TS.RegionId=TR.RegionID
                                                                  where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and TSU.statusid='p' and TSU.note is not null and Len(TSU.note)>0
                                                                  order by RegionID, StateID
                                      ");

            sqlDataTextRowCount.Replace("$BeginForCYMonth$", BeginForCYMonth.ToString());
            sqlDataTextRowCount.Replace("$EndForCYMonth$", EndForCYMonth.ToString());
            sqlDataTextRowCount.Replace("$Loc$", strLoc);

            strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, strSqlDataTextRowCount);
            xlt.Open(templatePath);
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            xlt.BindData(dsDataTextRow, "Rpt742Remark", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            xlt.Process();
            return xlt;
        }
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