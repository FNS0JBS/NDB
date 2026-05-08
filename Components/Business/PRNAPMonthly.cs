/* FOOD STAMP PROGRAM
 * JB May 16, 2007
 * */
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Configuration;

namespace Ndb8.Business 
{
	
	
	public class NdbPRNAPMonthly : SCReport 
	{
		protected string[] elementArray;
		//protected string title;
		protected bool nextyear = false;	//decide show new phiscal year	
		protected int mn; //decide show how many current phiscal year months
		protected bool fr = false;	//decide show four years data on end of November
		
		private new void init()
		{
			
			string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd"); //the date of generated report
                        //get the day and month
			int mmdd = Convert.ToInt32(datenow.Substring(4,4)); //mmdd
			//get the month
			mn = Convert.ToInt32(datenow.Substring(4,2)); //months
		       //get the year
                       reportTime = datenow.Substring(0, 4);
			
			if(mmdd > 1125&&mmdd <= 1215)
			{
				nextyear = true;
				fr = true;
				mn = 11;
			}
			if(mmdd > 1215)
			{
				reportTime = (Convert.ToInt32(reportTime) + 1).ToString();
				mn = 0;
			}
            //CER 1685
            if (TimeIn != "")
            {
                datenow = TimeIn.Substring(0, 6) + "01";
                mn = Convert.ToInt32(datenow.Substring(4, 2)); //months
                if (mn > 9)
                {
                    mn = mn - 9;
                    reportTime = (int.Parse(datenow.Substring(0, 4)) + 1).ToString();
                }
                else
                {
                    mn = mn + 3;
                    reportTime = datenow.Substring(0, 4);
                }
            }   
		
			LocationIn = "43";
			elementList = "60045,60044,60046,60047,60048"; //hard code elementary list
			this.elementArray=elementList.Split(new Char[] {','});
			this.elementNumber = this.elementArray.Length;
			for(int i=0;i<this.elementNumber;i++) 
			{
				this.elementArray[i].Trim();
				if(elementArray[i].IndexOf(':')<0) elementArray[i] = elementArray[i]+"::";
			}
		}
		public NdbPRNAPMonthly() 
		{
			reportId = "PR NAP MONTHLY";
			
		}

		public NdbPRNAPMonthly(string _reportName,string _reportTime,string _reportLocation, string _elementList):base(_reportName,_reportTime,_reportLocation,_elementList)
		{
			this.elementArray=_elementList.Split(new Char[] {','});
			this.elementNumber = this.elementArray.Length;
			for(int i=0;i<this.elementNumber;i++) this.elementArray[i].Trim();
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			init();
			// get year data set
			string timeList = "";
			int CYMonth = Int32.Parse(reportTime);
            //if(!nextyear)
            //    reportTime = (CYMonth-1).ToString();

			//-----------------------------------
			//CER 1685
            //if (TimeIn != "")
            //{
            //    if (int.Parse(TimeIn.Substring(4, 2)) > 9)
            //    {
            //        reportTime = (int.Parse(TimeIn.Substring(0, 4)) + 1).ToString();
            //        CYMonth = int.Parse(reportTime);
            //    }
            //}
			//-----------------------------------

			int timeNumber = 2;
			for(int i=0;i<timeNumber;i++)
			{
				timeList += (Convert.ToInt32(reportTime)-i).ToString();
				if(i<timeNumber-1) timeList += " ,";
			}
			string sqlColumn = "";
			for(int i=0;i<elementNumber;i++)
			{
				sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
				sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END)) END, ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			string sqlStatementTemplate = @"
				SELECT NN.TimeString, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitTime('$TIMELIST$')
				) NN ON MM.TimeId = NN.TimeString
				GROUP BY NN.TimeString
				ORDER BY NN.TimeString $ORDER$
			";
			/*
			 * CER 1190 - The following ElementIDs should be averaged and not summed:
			 *            53008, 53009, 53010, 53011, 53012
			 * sqlFYSummaryFilter is introduced to provide the fix for CER 1190.
			 */
			
			NdbQuery ndbQuery = new NdbQuery("Preload", this.elementList, timeList, "43");
			sqlStatement = ndbQuery.Sql + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","DESC");

			DataSet yearDs = executeSQLDataSet(sqlStatement);

			// get first year data set
			timeList = "";
			for(int i=10;i<=12;i++) timeList += ((CYMonth-2)*100+i).ToString()+",";
			for(int i=1;i<=9;i++) 
			{
				timeList += ((CYMonth-1)*100+i).ToString();
				if(i!=9) timeList += ",";
			}
			ndbQuery = new NdbQuery("Preload", this.elementList, timeList, "43");
			sqlStatement = ndbQuery.Sql + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","ASC");

			DataSet firstYearDs = executeSQLDataSet(sqlStatement);
			
			// get second year data set
			timeList = "";
			for(int i=10;i<=12;i++) timeList += ((CYMonth-1)*100+i).ToString()+",";
			for(int i=1;i<=9;i++) 
			{
				timeList += (CYMonth*100+i).ToString();
				if(i!=9) timeList += ",";
			}
			ndbQuery = new NdbQuery("Preload", this.elementList, timeList, "43");
			
			sqlStatement = ndbQuery.Sql + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","ASC");

			//----------------
			//CER 1685
			if (TimeIn != "")
				sqlStatement = sqlStatement.Replace(GetCYMonthEndDate() + " AND E.Is366A = 0", TimeIn.Substring(0, 6) + " AND E.Is366A = 0");
			//----------------

			DataSet secondYearDs = executeSQLDataSet(sqlStatement);

			//SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/PRNAPMONTHLY.xls";
			xlw.Open(reportTemplatePath);
			xlw.set_DataSource("yearData", 65000, yearDs);
			xlw.set_DataSource("firstYearData", 65000, firstYearDs);
			xlw.set_DataSource("secondYearData", 65000, secondYearDs);
			xlw.set_DataSource("reportTime", 65000, CYMonth);
			//xlw.set_DataSource("title",1, title);
			

			//get header column information
			object[,] header = new Object[1,elementNumber];
			for(int i=0;i<elementNumber;i++) header[0,i]= getElementDescription(elementArray[i]);
			
			// convert to application
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			// edit footer
			SetFooter();

			// late formatting-- hard coded, need to be improved later on
			SACells cells = xlApp.Worksheets[tabIndex].Cells;

			// add FY to year number
			for(int i=0;i<timeNumber;i++)
			{
				cells[6+i,1].Value = "FY "+cells[6+i,1].Value.ToString();
			}
			cells[7+timeNumber,1].Value = "FY "+(CYMonth-1).ToString();
			cells[20+timeNumber,1].Value = "FY "+CYMonth.ToString();
			
			//Francis add on Nov.25 2008 to replace the FY dynamically in the footnote
			
			cells[33+timeNumber,1].Value = cells[33+timeNumber,1].Value.ToString().Replace("#Last2Years#",(CYMonth-1).ToString() + "-" + CYMonth.ToString());


			//format the date display text
			for(int i=0;i<12;i++)
			{
				int displayCYMonth = Int32.Parse(cells[8+timeNumber+i,1].Value.ToString());
				cells[8+timeNumber+i,1].Value = new System.DateTime(displayCYMonth/100,displayCYMonth%100,1).ToString("MMM yyyy");
				displayCYMonth = Int32.Parse(cells[21+timeNumber+i,1].Value.ToString());
				cells[21+timeNumber+i,1].Value = new System.DateTime(displayCYMonth/100,displayCYMonth%100,1).ToString("MMM yyyy");
				
			}
			
			string[] monthName = new string[] {"January","February","March", "April", "May", "June","July", "August", "September", "October","November","December"};
			cells[2,1].Value = "( Data as of " + monthName[System.DateTime.Today.Month-1] +" " + System.DateTime.Today.Day.ToString()+ ", " + System.DateTime.Today.Year.ToString() + ")";

			SAWorksheet sheet = xlApp.Worksheets[1];
			for( int i = 26+ mn; i <37; i++)	//hide unnecessary data
				sheet.Cells.set_RowHeight(i,0);
			//if(!fr)
			//	sheet.Cells.set_RowHeight(9,0); //hide fourth year data
   //         for (int i = 11; i < 24; i++)	//hide unnecessary data
   //             sheet.Cells.set_RowHeight(i, 0);
			
			return xlApp;
		}


		protected override void formatElementCol(int elementIndex, string formatString) 
		{

			formatDecimalColumn( elementColStart+ 2*elementIndex, xlApp.Worksheets[1], formatString);
		}


		private string ConvertSQLToCurrentMonth(string sql)
		{
			Ndb8.Business.Lookup lookup = new Lookup();
			int CYMonthEnd = lookup.GetNdbCutOffTime(NdbConstant.DB_ANALYSIS);
			int CYMonthCurrent = lookup.IncrementCYMonthByOne(CYMonthEnd);
			string oldValue = "(M.CYMonth <= " + CYMonthEnd.ToString() + " AND E.Is366A = 0)";
			string newValue = "(M.CYMonth <= " + CYMonthCurrent.ToString() + " AND E.Is366A = 0)";
			return sql.Replace(oldValue, newValue);
		}

		//get Preload CYMonth End Date
		private string GetCYMonthEndDate()
		{
			string retval = "";
			string sql = "";
			SqlDataReader dr;

			sql = "SELECT CYMonthEnd FROM TNdbDatabase WHERE NdbDatabaseId = 'Preload'";
			
			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				if (dr.Read())
					retval = dr[0].ToString();

				dr.Close();
			}
			catch //(Exception e)
			{
			}

			return retval.Trim();
		}
		
		/*public class NdbSC2S : NdbSC2 {
			public NdbSC2S(){
				reportId = "SC2s";
				title = "SC2s - UP TO 50 VARIABLES - MONTHLY/ANNUAL DATA";
			}
		}*/
	}
}