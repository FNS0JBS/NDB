using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Data.SqlClient;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.IO;
using System.Threading;
using System.Net.Mail;
using SoftArtisans.OfficeWriter.ExcelWriter;

namespace Ndb8.Web.Admin
{
    public partial class AutoGenUSDADataLakeReport : PageBase
    {
        new protected Ndb8.Web.Header Header;
        protected Ndb8.Web.TabMenu TabMenu;
        AdminUserLookup AdminLookup = new AdminUserLookup();
        Lookup lookup = new Lookup();
        //public delegate void Worker();


        public void getdataandsavetoserverfolder(string destfolder)
        {
            Thread worker = new Thread(() => Work(destfolder));
            worker.Start();
        }

        public static void Work(string strDrive)
        {
            try
            {
                GetDataLakeData getter2 = new GetDataLakeData();
                getter2.datafolder = strDrive;

                getter2.savedata();
            }
            catch (Exception ex)
            {
                try
                {   //if fail, send e-mail.
                    string mailBody = "AutoGen Data Lake data failed because:" + ex.Message;
                    string mailSubject = "AutoGen data for Data Lake failed";
                    
                    //bool returnValue = false;

                    MailAddress from = new MailAddress("SM.FN.NDBAdmin@usda.gov");
                    MailAddress to = new MailAddress("FNNDBTeam@usda.gov");

                    MailMessage message = new MailMessage(from, to);

                    message.Subject = mailSubject;
                    message.IsBodyHtml = true;
                    message.Body = mailBody;
                    //SmtpMail.SmtpServer = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
                    string SmtpServer = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
                    SmtpClient client = new SmtpClient(SmtpServer);

                    client.Send(message);

                }
                catch { }
            }
        }

        protected void Page_Load(object sender, EventArgs e)
        {
            
            if (IsSignIn)
            {
                if (!IsPostBack)
                {
                    DataSet ds = lookup.GetDataBaseUpdateTime(NdbConstant.DB_PUBLIC);
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        DataRow dr = ds.Tables[0].Rows[0];

                        lblCurrentData.Text = "\u2022 Current data until: " +  dr["DEnd"].ToString();
                        
                    }

                }
            }
        }


        protected void OK1_Click(object sender, System.EventArgs e)
        {

            GetDataLakeData getter = new GetDataLakeData();
            string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
            getter.datafolder = strDrive;

            //string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "\\USDAdatalakeTemplate.xlsx";


            if (HttpContext.Current.Session["DataLakeDataMonth"] == null)
            {
                getdataandsavetoserverfolder(strDrive);
                getter.getdata();
            }
            else
            {
                int sessionint = (int)HttpContext.Current.Session["DataLakeDataMonth"];
                getter.getcurrentmonth();
                if (getter.currentmonth != sessionint)
                {
                    getter.getdata();
                    //getdataandsavetoserverfolder(strDrive);
                }
                else
                {
                    getter.data = (DataSet)HttpContext.Current.Session["DataLakeData"];
                }
            }

            DataTableToExcel(getter.data.Tables[0], getter.data.Tables[2], getter.filename1);

        }

        protected void OK2_Click(object sender, System.EventArgs e)
        {
            GetDataLakeData getter = new GetDataLakeData();
            string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
            getter.datafolder = strDrive;

            if (HttpContext.Current.Session["DataLakeDataMonth"] == null)
            {
                getter.getdata();
            }
            else
            {
                int sessionint = (int)HttpContext.Current.Session["DataLakeDataMonth"];
                getter.getcurrentmonth();
                if (getter.currentmonth != sessionint)
                {
                    getter.getdata();
                }
                else
                {
                    getter.data = (DataSet)HttpContext.Current.Session["DataLakeData"];
                }
            }

            DataTableToExcel(getter.data.Tables[1],getter.data.Tables[3], getter.filename2);
        }
        /**
        protected void OK3_Click(object sender, System.EventArgs e)
        {
            GetDataLakeData getter = new GetDataLakeData();
            string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
            getter.datafolder = strDrive;

            if (HttpContext.Current.Session["DataLakeDataMonth"] == null)
            {
                getter.getdata();
            }
            else
            {
                int sessionint = (int)HttpContext.Current.Session["DataLakeDataMonth"];
                getter.getcurrentmonth();
                if (getter.currentmonth != sessionint)
                {
                    getter.getdata();
                }
                else
                {
                    getter.data = (DataSet)HttpContext.Current.Session["DataLakeData"];
                }
            }

            DataTableToCSV(getter.data.Tables[2], getter.filename3);
        }
        protected void OK4_Click(object sender, System.EventArgs e)
        {
            GetDataLakeData getter = new GetDataLakeData();
            string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
            getter.datafolder = strDrive;

            if (HttpContext.Current.Session["DataLakeDataMonth"] == null)
            {
                getter.getdata();
            }
            else
            {
                int sessionint = (int)HttpContext.Current.Session["DataLakeDataMonth"];
                getter.getcurrentmonth();
                if (getter.currentmonth != sessionint)
                {
                    getter.getdata();
                }
                else
                {
                    getter.data = (DataSet)HttpContext.Current.Session["DataLakeData"];
                }
            }

            DataTableToCSV(getter.data.Tables[3], getter.filename4);
        }**/


        public void DataTableToCSV(DataTable dt, string filename)
        {
            StringBuilder sb = new StringBuilder();

            IEnumerable<string> columnNames = dt.Columns.Cast<DataColumn>().
                                              Select(column => column.ColumnName);
            sb.AppendLine(string.Join(",", columnNames));

            foreach (DataRow row in dt.Rows)
            {
                IEnumerable<string> fields = row.ItemArray.Select(field => field.ToString());
                sb.AppendLine(string.Join(",", fields));
            }

            Page.Response.Clear();
            Page.Response.AddHeader("content-disposition", "attachment; filename=" + filename);
            Page.Response.AddHeader("content-type", "text/csv");

            using (StreamWriter writer = new StreamWriter(Response.OutputStream))
            {
                writer.Write(sb.ToString());
            }
            Response.End();
        }

        public void DataTableToExcel(DataTable dt1, DataTable dt2, string filename)
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/USDAdatalakeTemplate.xlsx";
            xlw.Open(reportTemplatePath);

            DataBindingProperties dataProps = xlw.CreateDataBindingProperties();
            xlw.BindData(dt1, "dataSR1", dataProps);
            xlw.BindData(dt2, "dataSR2", dataProps);
            xlw.Process();
            xlw.Save(Page.Response, filename, false);
        }

    }


    public class GetDataLakeData
    {
        public string DataBaseName = "PUBLIC";
        public string ElementList = @"";
        public string timeList = @"";
        public string yearlist = @"";
        public string monthlist = @"";
        public string threeMonths = @"";
        public string locationlist = @"";
        public string ElementMeta = @"";
        public int reportTime;
        public int currentmonth;
        public int numofbackoffYears = 4;
        public int numofElements = 115;
        public DataSet data;
        public string datafolder = "";
        public string filename1 = "NDB_ParticipationCostsTotalYearly.xlsx";
        public string filename2 = "NDB_ParticipationCostsTotalMonthly.xlsx";
        //public string filename1 = "$NofE$ElementsUSTotalYearly$YearRange$.csv";
        //public string filename2 = "$NofE$ElementsUSTotal3MonthsData$Month$.csv";
        //public string filename3 = "$NofE$ElementsStateLevelYearly$YearRange$.csv";
        //public string filename4 = "$NofE$ElementsStateLevel3MonthsData$Month$.csv";

        public void getdata()
        {
            getcurrentmonth();
            getElementList();
            getTimeList();
            getLocationList();

            NdbQuery ndbQuery1 = new NdbQuery(DataBaseName, this.ElementList, this.timeList, "0");
            NdbQuery ndbQuery2 = new NdbQuery(DataBaseName, this.ElementList, this.timeList, this.locationlist);

            string ndbQuerysql1 = ndbQuery1.Sql;
            string ndbQuerysql2 = ndbQuery2.Sql;


            string sql1 = @";With T1 as 
(select T1.*, T2.*, T3.FormatString from 
(values $ElementMeta$ 
) T1(ElementId, Program, ProgramFullName, ElementLongName, ElementShortName,ElementProperty ) 
join (values $yearlist$) T2(FiscalYear) on 1=1 
left join D2I..TElementFormat T3 on T1.ElementId =T3.ElementId 
) 
SELECT  T1.Program, T1.ProgramFullName,T1.ElementLongName,T1.ElementShortName,T1.ElementProperty,T1.FiscalYear as Time,  'USA' as Location, 
case 
when T999.CellValue is NULL then cast('NULL' as nvarchar) 
else cast(T999.CellValue as nvarchar) 
end 
as Number, 
case  
when T999.CellValue is NULL then  cast('NULL' as nvarchar)  
ELSE 
	case when FormatString ='#,##0.00' then cast(FORMAT(T999.CellValue, 'N') as nvarchar) 
	else 
		case ElementProperty 
		when  '%' then cast(FORMAT(T999.CellValue, 'P') as nvarchar) 
		else  cast(T999.CellValue as nvarchar) 
		end 
	end 
end as FormattedValue, 'NULL' as [State Abbrev], 'NULL' as Region 
from T1 left join 
@MeasureTime T999 
on T1.ElementId =T999.ElementId  and T1.FiscalYear=T999.TimeId and T999.FiscalMonth is null 
";
            string sql2 = @";With T1 as 
(select T1.*, T2.*, T3.FormatString from 
(values $ElementMeta$ 
) T1(ElementId, Program, ProgramFullName, ElementLongName, ElementShortName,ElementProperty ) 
join (values $monthlist$) T2(FiscalYear) on 1=1 
left join D2I..TElementFormat T3 on T1.ElementId =T3.ElementId 
) 
SELECT  T1.Program, T1.ProgramFullName,T1.ElementLongName,T1.ElementShortName,T1.ElementProperty,T1.FiscalYear as Time,  'USA' as Location, 
case 
when T999.CellValue is NULL then cast('NULL' as nvarchar) 
else cast(T999.CellValue as nvarchar) 
end 
as Number,  
case  
when T999.CellValue is NULL then  cast('NULL' as nvarchar) 
ELSE 
case when FormatString ='#,##0.00' then cast(FORMAT(T999.CellValue, 'N') as nvarchar) 
	else 
		case ElementProperty 
		when  '%' then cast(FORMAT(T999.CellValue, 'P') as nvarchar)
		else  cast(T999.CellValue as nvarchar) 
		end
	end
end as FormattedValue, 'NULL' as [State Abbrev], 'NULL' as Region 
from T1 left join 
@MeasureTime T999 
on T1.ElementId =T999.ElementId  and T1.FiscalYear=T999.TimeId and T999.FiscalMonth is not null 
";

            string sql3 = @";With T1 as 
(select T1.*, T2.*, T3.FormatString, T4.StateId, T4.Name, T4.Shortname as StateShortName, T5.Shortname as RegionShortName from 
(values $ElementMeta$ 
) T1(ElementId, Program, ProgramFullName, ElementLongName, ElementShortName,ElementProperty ) 
join (values $yearlist$) T2(FiscalYear) on 1=1 
left join D2I..TElementFormat T3 on T1.ElementId =T3.ElementId 
left join D2I..TState T4 on 1=1 
left join D2I..TRegion T5 on T4.RegionId =T5.RegionId 
) 
SELECT T1.Program, T1.ProgramFullName,T1.ElementLongName,T1.ElementShortName,T1.ElementProperty,T1.FiscalYear as Time, T1.Name as Location, 
case 
when T999.CellValue is NULL then cast('NULL' as nvarchar) 
else cast(T999.CellValue as nvarchar) 
end 
as Number,   
case  
when T999.CellValue is NULL then  cast('NULL' as nvarchar)
ELSE 
	case when FormatString ='#,##0.00' then cast(FORMAT(T999.CellValue, 'N') as nvarchar) 
	else 
		case ElementProperty 
		when  '%' then cast(FORMAT(T999.CellValue, 'P') as nvarchar)  
		else  cast(T999.CellValue as nvarchar)  
		end 
	end 
end as FormattedValue, T1.StateShortName as [State Abbrev], T1.RegionShortName as Region 
from T1 left join 
@MeasureTime T999 
on T1.ElementId =T999.ElementId and T1.StateId=T999.LocationId and T1.FiscalYear=T999.TimeId and T999.FiscalMonth is null 
";

            string sql4 = @";With T1 as 
(select T1.*, T2.*, T3.FormatString, T4.StateId, T4.Name, T4.Shortname as StateShortName, T5.Shortname as RegionShortName from 
(values $ElementMeta$ 
) T1(ElementId, Program, ProgramFullName, ElementLongName, ElementShortName,ElementProperty ) 
join (values $monthlist$) T2(FiscalYear) on 1=1 
left join D2I..TElementFormat T3 on T1.ElementId =T3.ElementId 
left join D2I..TState T4 on 1=1 
left join D2I..TRegion T5 on T4.RegionId =T5.RegionId  
) 
SELECT T1.Program, T1.ProgramFullName,T1.ElementLongName,T1.ElementShortName,T1.ElementProperty,T1.FiscalYear As Time, T1.Name as Location,  
case 
when T999.CellValue is NULL then cast('NULL' as nvarchar) 
else cast(T999.CellValue as nvarchar) 
end 
as Number,  
case  
when T999.CellValue is NULL then  cast('NULL' as nvarchar) 
ELSE 
case when FormatString ='#,##0.00' then cast(FORMAT(T999.CellValue, 'N') as nvarchar) 
	else 
		case ElementProperty 
		when  '%' then cast(FORMAT(T999.CellValue, 'P') as nvarchar) 
		else  cast(T999.CellValue as nvarchar)  
		end 
	end 
end as FormattedValue, T1.StateShortName as [State Abbrev], T1.RegionShortName as Region 
from T1 left join 
@MeasureTime T999 
on T1.ElementId =T999.ElementId and T1.StateId=T999.LocationId and T1.FiscalYear=T999.TimeId and T999.FiscalMonth is not null 
";
            ndbQuerysql1 = ndbQuerysql1 + sql1 + sql2;
            ndbQuerysql2 = ndbQuerysql2 + sql3 + sql4;

            ndbQuerysql1 = ndbQuerysql1.Replace("$ElementMeta$", ElementMeta).Replace("$yearlist$", yearlist).Replace("$monthlist$", monthlist).Replace("RCCI's", "RCCI''s");
            ndbQuerysql2 = ndbQuerysql2.Replace("$ElementMeta$", ElementMeta).Replace("$yearlist$", yearlist).Replace("$monthlist$", monthlist).Replace("RCCI's", "RCCI''s");

            data = SqlAccess.ExecuteDataset(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, ndbQuerysql1);
            DataSet data2 = SqlAccess.ExecuteDataset(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, ndbQuerysql2);
            data2.Tables[0].TableName = "StateYearly";
            data2.Tables[1].TableName = "StateMonthly";

            data.Merge(data2);

            if (HttpContext.Current != null)
            {
                HttpContext.Current.Session["DataLakeData"] = data;
                HttpContext.Current.Session["DataLakeDataMonth"] = currentmonth;
            }
        }

        public void getcurrentmonth()
        {
            string sql = @"select CYMonthEnd from TNdbDatabase 
where NdbDatabaseId ='" + DataBaseName + "'";
            string month = SqlAccess.ExecuteScalar(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();
            if (month != null)
            {
                currentmonth = Int32.Parse(month);
                Lookup lookup = new Lookup();
                int fiscalyear = lookup.GetFiscalYear(currentmonth);
                if (currentmonth % 100 == 1)
                {
                    int previousyear = fiscalyear - 1;
                    this.monthlist = "(" + currentmonth.ToString() + "),(" + previousyear.ToString() + "12),(" + (currentmonth - 100).ToString() + ")";
                    this.threeMonths = currentmonth.ToString() + "," + previousyear.ToString() + "12," + (currentmonth - 100).ToString();
                }
                else
                {
                    this.monthlist = "(" + currentmonth.ToString() + "),(" + (currentmonth - 1).ToString() + "),(" + (currentmonth - 100).ToString() + ")";
                    this.threeMonths = currentmonth.ToString() + "," + (currentmonth - 1).ToString() + "," + (currentmonth - 100).ToString();
                }
                reportTime = fiscalyear;
                string yearrange = "FY" + (fiscalyear - 4).ToString().Substring(2) + "-FY" + fiscalyear.ToString().Substring(2);
                
            }



        }

        public void getElementList()
        {
            this.ElementList = @"";
            this.ElementMeta = @"";
            StringBuilder elementlist = new StringBuilder();
            StringBuilder elementMeta = new StringBuilder();

            string reportTemplatePath = "";
            reportTemplatePath = this.datafolder + "/USDAdatalake.xlsx";
            ExcelApplication exlapp = new ExcelApplication();
            Workbook wb = exlapp.Open(reportTemplatePath);
            for (int i = 1; i <= numofElements; i++)
            {
                elementlist.Append(wb.Worksheets[0].Cells[i, 0].Value.ToString());
                if (i < numofElements) elementlist.Append(",");
                elementMeta.AppendLine(wb.Worksheets[0].Cells[i, 7].Value.ToString());
            }
            this.ElementList = elementlist.ToString();
            this.ElementMeta = elementMeta.ToString();
        }



        public void getTimeList()
        {
            this.timeList = @"";
            this.yearlist = @"(";

            for (int year = numofbackoffYears; year >= 0; year--)
            {
                string CYMonth;
                
                CYMonth = Convert.ToString(reportTime - year);

                timeList += CYMonth + ",";
                yearlist += (reportTime - year).ToString();


                if (year > 0)
                {
                    yearlist += "),(";
                }

            }
            yearlist += ")";
            timeList += threeMonths;

        }
        public void getLocationList()
        {
            Lookup lookup = new Lookup();
            this.locationlist = lookup.GetStateAll(); ;
        }

        public void savedata()
        {
            string strDrive = this.datafolder;
            string strLocal = strDrive.Split(':')[0];
            string destFileFolder = strLocal + @":\\data\DataLake\";
            string templatepath = this.datafolder + "\\USDAdatalakeTemplate.xlsx";

            if (!Directory.Exists(destFileFolder))
            {//create the folder if not exist
                DirectoryInfo di = Directory.CreateDirectory(destFileFolder);
            }
            else
            {//clean up existing files
                DirectoryInfo di = new DirectoryInfo(destFileFolder);

                foreach (FileInfo file in di.GetFiles())
                {
                    file.Delete();
                }
            }


            getdata();

            DataTableToExcel(data.Tables[0], data.Tables[2], destFileFolder + filename1, templatepath);
            DataTableToExcel(data.Tables[1], data.Tables[3], destFileFolder + filename2, templatepath);
            

        }

        public void DataTableToCSV(DataTable dt, string filename)
        {
            StringBuilder sb = new StringBuilder();

            IEnumerable<string> columnNames = dt.Columns.Cast<DataColumn>().
                                              Select(column => column.ColumnName);
            sb.AppendLine(string.Join(",", columnNames));

            foreach (DataRow row in dt.Rows)
            {
                IEnumerable<string> fields = row.ItemArray.Select(field => field.ToString());
                sb.AppendLine(string.Join(",", fields));
            }


            using (StreamWriter writer = new StreamWriter(filename))
            {
                writer.Write(sb.ToString());
            }

        }

        public void DataTableToExcel(DataTable dt1, DataTable dt2, string filename, string templatepath)
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            
            xlw.Open(templatepath);

            DataBindingProperties dataProps = xlw.CreateDataBindingProperties();
            xlw.BindData(dt1, "dataSR1", dataProps);
            xlw.BindData(dt2, "dataSR2", dataProps);
            xlw.Process();
            xlw.Save(filename);
        }

    }

}