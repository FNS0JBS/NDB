#region File_Summary
///<summary>
///########################################################################
///
/// File Name:			NdbSC11A.cs
/// Goal:				Implement CER 1441 for Steve Issacsson's  
///						reports automation
/// Description:        Automation for report NdbSC11. Adjusting # & % 
///                     and comparision Month, year
/// Aurthor:			Xiuping Xu 
/// History:			First Version: 12/12/2007
/// 
///########################################################################
///</summary>
#endregion File_Summary

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSC11A : SCReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;

		//for CER 1441
		int [] arrRegionNumInt = new int[8]; 
		int counterInt = 0, offsetInt = 0;
		double [] arrRegionTotalDiffDouble = new double [8];
		double totalDiffDouble = 0.0;

		public NdbSC11A(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList){
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);

			timeNumber = 3;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			LocationIn = "0";
			base.init();
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);

			timeNumber = 3;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}
		public NdbSC11A() {
		}

		private DataSet getReportData(string locationType,int location){
			// sql statement template
			string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId
			";
			// build column list sub-sql statement
			string sqlColumn = "";
			for(int i=0;i<timeNumber;i++){
				//sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
				sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) END T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT"+timeArray[i]+"],";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			string locationList = "";
			if(locationType == "STATE"){
				string stateList = "";
				string sqlStateList = "SELECT * FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId WHERE R.RegionId = " + location.ToString();
				DataSet stateListDS = executeSQLDataSet(sqlStateList);
				foreach ( DataRow row in stateListDS.Tables[0].Rows){
					stateList += row["StateId"] +",";
				}
				locationList = stateList.Remove(stateList.LastIndexOf(","),1);
			}
			else if(locationType == "DOD"){
				locationList = "80,81,82,85";
			}
			else{
				locationList = location.ToString();
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE" || locationType == "DOD"){
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY 1";
			}
			else if(locationType == "REGION"){
				sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
			}
			else{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, locationList);
            ndbQuery.IsSC4 = true;  //CR 2186
			if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
			{
				Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
				sqlStatement = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
			}
			else
				sqlStatement = ndbQuery.Sql + sqlStatement;
			return executeSQLDataSet(sqlStatement);
		}
		public override SAExcelApplication GenerateWorkBook() {
			init();
			DataSet dataSR1 = getReportData("STATE",-8);
			DataSet dataR1 = getReportData("REGION",-8);
			DataSet dataSR2 = getReportData("STATE",-7);
			DataSet dataR2 = getReportData("REGION",-7);
			DataSet dataSR3 = getReportData("STATE",-6);
			DataSet dataR3 = getReportData("REGION",-6);
			DataSet dataSR4 = getReportData("STATE",-5);
			DataSet dataR4 = getReportData("REGION",-5);
			DataSet dataSR5 = getReportData("STATE",-4);
			DataSet dataR5 = getReportData("REGION",-4);
			DataSet dataSR6 = getReportData("STATE",-3);
			DataSet dataR6 = getReportData("REGION",-3);
			DataSet dataSR7 = getReportData("STATE",-2);
			DataSet dataR7 = getReportData("REGION",-2);
			DataSet dataSR8 = getReportData("DOD",-1);
			DataSet dataR8 = getReportData("REGION",-1);
			DataSet dataR0 = getReportData("US",0);

			//--------------------------------
			//get the row number for each region
			counterInt = 0;
			arrRegionNumInt[counterInt] = dataSR1.Tables[0].Rows.Count; 
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR2.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR3.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR4.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR5.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR6.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR7.Tables[0].Rows.Count;
			counterInt += 1;
			arrRegionNumInt[counterInt] = dataSR8.Tables[0].Rows.Count;

			//calculating totla region different numbers
			CalcRegionTotalDiff(dataSR1,arrRegionNumInt[0], 0);
			CalcRegionTotalDiff(dataSR2,arrRegionNumInt[1], 1);
			CalcRegionTotalDiff(dataSR3,arrRegionNumInt[2], 2);
			CalcRegionTotalDiff(dataSR4,arrRegionNumInt[3], 3);
			CalcRegionTotalDiff(dataSR5,arrRegionNumInt[4], 4);
			CalcRegionTotalDiff(dataSR6,arrRegionNumInt[5], 5);
			CalcRegionTotalDiff(dataSR7,arrRegionNumInt[6], 6);
			CalcRegionTotalDiff(dataSR8,arrRegionNumInt[7], 7);
			//--------------------------------

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			// set column header info
			object[,] header = new Object[1,timeNumber+2];
			header[0,0] = new DateTime(Int32.Parse(timeArray[0].Substring(0,4)),Int32.Parse(timeArray[0].Substring(4,2)),1).ToString("MMM yyyy");
			header[0,1] = new DateTime(Int32.Parse(timeArray[1].Substring(0,4)),Int32.Parse(timeArray[1].Substring(4,2)),1).ToString("MMM yyyy");
			header[0,2] = new DateTime(Int32.Parse(timeArray[2].Substring(0,4)),Int32.Parse(timeArray[2].Substring(4,2)),1).ToString("MMM yyyy");
//			header[0,3] = "% Change " + header[0,1].ToString() +" - " + header[0,2].ToString();
			header[0,3] = "% Change " + header[0,0].ToString() +" - " + header[0,2].ToString();
//			header[0,4] = "% Change " + header[0,0].ToString() +" - " + header[0,2].ToString();
			header[0,4] = "# Change " + header[0,0].ToString() +" - " + header[0,2].ToString();
			xlw.set_DataSource("header", 65000, header);

			xlw.set_DataSource("dataSR1", 65000, dataSR1);
			xlw.set_DataSource("dataSR2", 65000, dataSR2);
			xlw.set_DataSource("dataSR3", 65000, dataSR3);
			xlw.set_DataSource("dataSR4", 65000, dataSR4);
			xlw.set_DataSource("dataSR5", 65000, dataSR5);
			xlw.set_DataSource("dataSR6", 65000, dataSR6);
			xlw.set_DataSource("dataSR7", 65000, dataSR7);
			xlw.set_DataSource("dataSR8", 65000, dataSR8);
			xlw.set_DataSource("dataR1", 65000, dataR1);
			xlw.set_DataSource("dataR2", 65000, dataR2);
			xlw.set_DataSource("dataR3", 65000, dataR3);
			xlw.set_DataSource("dataR4", 65000, dataR4);
			xlw.set_DataSource("dataR5", 65000, dataR5);
			xlw.set_DataSource("dataR6", 65000, dataR6);
			xlw.set_DataSource("dataR7", 65000, dataR7);
			xlw.set_DataSource("dataR8", 65000, dataR8);
			xlw.set_DataSource("dataR0", 65000, dataR0);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			// convert to application
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			// edit footer
			SetFooter();
			// post formatting
			SACells cells = xlApp.Worksheets[tabIndex].Cells;
			// format the report element name
			//cells[3,1].Value = cells[3,1].Value.ToString().Replace("$ElementName$",this.elementList).ToUpper();
			cells[3,1].Value = getElementDescription(this.elementList.ToUpper());
			formatDecimalElements();
            for (int i = 0; i < 77; i++)
            {
                cells[5 + i, 9].Format = cells[5 + i, 2].Format;
            }
			//-------------------------------
			//calculating the Region Total difference numbers for percentage

			offsetInt = 5;
			for (int i = 0; i < 8; i++)
			{
				if (arrRegionTotalDiffDouble[i] == 0.0)
					cells[offsetInt + arrRegionNumInt[i], 9].Value = "--";
				else
					cells[offsetInt + arrRegionNumInt[i], 9].Value = arrRegionTotalDiffDouble[i];

				offsetInt = offsetInt + arrRegionNumInt[i] + 2;
			}
			totalDiffDouble = CalcUSTotalDiffNum();

			if(totalDiffDouble == 0.0)
				cells[offsetInt, 9].Value = "--";
			else
				cells[offsetInt, 9].Value = CalcUSTotalDiffNum();

			//-------------------------------

			return xlApp;
		}

		protected override void formatElementCol(int elementIndex, string formatString) {
			formatWholePage( 6, xlApp.Worksheets[1], formatString);
		}

		//Calculating the total region different number compare to same month last year
		protected void CalcRegionTotalDiff(DataSet RegionDS, int rowNum, int SequenceID)
		{
			arrRegionTotalDiffDouble[SequenceID] = 0.0;

			for (int i = 0; i < arrRegionNumInt[SequenceID]; i++)
				if ((RegionDS.Tables[0].Rows[i][2].ToString() != "--") && ((RegionDS.Tables[0].Rows[i][6].ToString() != "--")))
					arrRegionTotalDiffDouble[SequenceID] = arrRegionTotalDiffDouble[SequenceID] -
						Convert.ToDouble(RegionDS.Tables[0].Rows[i][2]) + Convert.ToDouble(RegionDS.Tables[0].Rows[i][6]);
		}

		//calculation US Total difference number
		protected double CalcUSTotalDiffNum()
		{
			double USTotalDouble = 0.0;

			for (int i = 0; i < 8; i++)
				USTotalDouble = USTotalDouble + arrRegionTotalDiffDouble[i];

			return USTotalDouble;
		}
	}
}