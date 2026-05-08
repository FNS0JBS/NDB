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


namespace Ndb8.Web.Admin
{
    public partial class AutoGenDashBoard : PageBase
    {
        new protected Ndb8.Web.Header Header;
        protected Ndb8.Web.TabMenu TabMenu;
        AdminUserLookup AdminLookup = new AdminUserLookup();
        Lookup lookup = new Lookup();
        protected void Page_Load(object sender, EventArgs e)
        {
            if (IsSignIn)
            {
                if (!IsPostBack)
                {
                    DataSet ds = lookup.GetDataBaseUpdateTime(Ndb8.Common.NdbConstant.DB_PUBLIC);
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        DataRow dr = ds.Tables[0].Rows[0];

                        lblCurrentData.Text = "\u2022 Current data until: " + dr["DEnd"].ToString();
                        
                    }

                }
            }
        }
        protected void OK_Click(object sender, System.EventArgs e)
        {
            string sql;
            ExcelTemplate xlw = new ExcelTemplate();            
            string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/GeneralProgramsDataDashBoard.xlsx";
            xlw.Open(reportTemplatePath);
            sql = @"declare @CYmonth int 
                    declare @Year int 
                   declare @beginYear int
                   select @beginYear=2010
                   select @CYMonth=CYMonthEnd 
                   from M1..TNDbDatabase
                   where NdbDatabaseID='public'
                    if CAST(Substring(CAST(@CYMonth as varchar(6)),5,2) as int)>9
                        select @Year=CAST(Substring(CAST(@CYMonth as varchar(6)),0,5) as int)+1  
                    else  
                        select @Year=CAST(Substring(CAST(@CYMonth as varchar(6)),0,5) as int)
   
                    select F.[Program Name], F.FiscalYear as [Fiscal Year], CAST(F.[Funds Spent] as decimal(18,0))  [Funds Spent], Isnull(CAST(P.Participation as decimal(18,0)),0) Participation
                    from 
                    (SELECT [Program Name], FiscalYear,
                    CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                    from 
                    (SELECT 'NSLP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                            SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                    FROM S3.dbo.TMeasure001 M
                    where elementID=1725 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                    GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                    ) M
                    group by  [Program Name],M.fiscalYear, M.AggregateMethod 

                    union 

                    SELECT [Program Name], FiscalYear,
                        CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                    ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                    from 
                        (SELECT 'SBP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                        SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                        FROM S3.dbo.TMeasure001 M
                        where elementID=1742 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                        GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                        ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union 
           
                SELECT [Program Name], FiscalYear,
                    CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                    (SELECT 'SFSP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                    SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                    FROM S3.dbo.TMeasure060 M
                    where elementID=60014 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                    GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                    ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                    CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                    WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                    ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                    (SELECT 'SNAP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                    Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                    FROM S3.dbo.TMeasure060 M
                    where elementID=60002 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                    GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                    ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                    CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                    WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                    ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                    (SELECT 'WIC' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                    Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                    FROM S3.dbo.TMeasure060 M
                    where elementID=60013 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                    GROUP BY  M.elementID, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 
                ) F

            left join
                (SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	            ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'NSLP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                    SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S3.dbo.TMeasure001 M
                where elementID=1713 and  fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
            ) M
            group by [Program Name],M.fiscalYear, M.AggregateMethod 

        union 

            SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	            ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
            from 
                (SELECT 'SBP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S3.dbo.TMeasure001 M
                where elementID=1743 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
            ) M
            group by [Program Name],M.fiscalYear, M.AggregateMethod 

        Union 

            SELECT [Program Name], FiscalYear,
            CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	            ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
        from 
            (SELECT 'SFSP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
            FROM S3.dbo.TMeasure004 M
            where elementID=4085 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
            GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
            ) M
            group by [Program Name],M.fiscalYear, M.AggregateMethod 

        Union

        SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
        from 
                (SELECT 'SNAP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S3.dbo.TMeasure030 M
                where elementID=30706 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
            ) M
            group by [Program Name],M.fiscalYear, M.AggregateMethod 

        Union

        SELECT [Program Name], FiscalYear,
        CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
        WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
        ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
        from 
            (SELECT 'WIC' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
            Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
            FROM S3.dbo.TMeasure048 M
            where elementID=48755 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
            GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
        ) M
        group by [Program Name],M.fiscalYear, M.AggregateMethod 

        ) P
 
        on P.[Program Name]=F.[Program Name] and P.FiscalYear=F.FiscalYear ";

   DataSet ds = SqlAccess.ExecuteDataset(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sql);
    DataBindingProperties dataProps = xlw.CreateDataBindingProperties();
    xlw.BindData(ds, "dataSR1", dataProps);
    xlw.Process();
    xlw.Save(Page.Response, "GeneralProgramsData.xlsx", false);
     }
    }
}