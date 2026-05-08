using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNPA101R1 : NdbReport 
	{

		
		string projectStr;
		SAWorksheet sheet;
		int worksheetCount;
		int Jump;


		ArrayList AgencyArray = new ArrayList();
		//DataView dv;
		
//		string reg1,reg2,reg3,reg4,reg5,national,regionaltotal;
//		int rowNumber;
		int RowJump;
//		int copyi;
//		int rowsinstate;
//		int firstrow;
//		int nodata;
//		int regionexists;
		//This variable is used to get data from state total dataset
//		int rowposition;
//		SAWorksheet Part1,Part2;

//		int statecount;
//		int state_count;
//		string state_name;
		string locationStr;
		int reportYear;
		string MonthAbbr;
//		string form_CellId;
		ArrayList nonITOArray = new ArrayList();
		ArrayList ITOArray = new ArrayList();
		int MonthCount;
//		int month_Count;
//		string[] tmpStr;
		decimal[] a = new decimal[12];
		decimal[] b = new decimal[12];
		decimal[] col18val = new decimal[12]; 

		
		
		protected string[] timeArray;
		private string sqlTime;//, sqlLocation;
		
		
		string  cymonthJuly;
		
		
		
		string CYMonthStart,CYMonthEnd;

		
		string year;
		
		
		int [] couponTotal = new int[36];
		int [] couponStateTotal = new int[36];
		int [] couponRegionTotal = new int[36];
		double [] coupon_US_Total = new double[36];
		string monthbymonth = ""; 
		
		
		

		string FYHeader = "";

		public NdbSNPA101R1() 
		{
			//this.ReportName = "SC12";
			this.ReportName = "SNPA101R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{

//			string sqlHeaderLoc, Region,State;
			
			MonthCount = 12;			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			projectStr = this.ProjectIn.Split(new Char[]{','})[0];		
			
			reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = reportYear.ToString() + "10";
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
				}				


				CYMonthEnd = timeStr;
				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr +" "+ reportYear.ToString();
			}		

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";
			
			for ( int monthGroup = Convert.ToInt32(CYMonthStart); monthGroup <= Convert.ToInt32(CYMonthEnd); monthGroup++)
			{
				monthbymonth = monthbymonth + monthGroup + ",";
				//int len = monthbymonth.Length;
				if ( (monthGroup % 100) ==12 )
				{
					monthGroup = monthGroup + 88;
				}
			}


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNPA101R1.xlsx",false);

			//Part1 = xlApp.Worksheets[1];
			//Part2 = xlApp.Worksheets[2];

//			Part1.Cells[1,14].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
//			Part1.Cells[2,14].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
//			Part2.Cells[1,15].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
//			Part2.Cells[2,15].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

			


			
			/*
			 * 
			 */
			locationStr = this.LocationIn.Split(new Char[]{','})[0];

			
				//Calling function to Retrieve Data
				RetrievingData("X");					

			
			
			return xlApp;
		}

	
		private void RetrievingData(string locationSelected)
		{
//			string active_region = "Select regionid from TState where stateid = " + locationStr;
//			DataSet dsactive_region = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, active_region);
						
					
			StringBuilder completedata = new StringBuilder(@"
										Select P.Description,FG.FoodGroupCode,
									C.CommodityCode,C.PackageWeight,C.PackageSize,C.Name,C.ShortName,
									FG.FoodGroupName,
									CC.ProgramId,C.CommodityId,CC.EntitlementCategoryCode,
									sum(case when ($OCT$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $OCT$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Oct,
									sum(case when ($NOV$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $NOV$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Nov,
									sum(case when ($DEC$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $DEC$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Dec,
									sum(case when ($JAN$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $JAN$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Jan,
									sum(case when ($FEB$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $FEB$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Feb,
									sum(case when ($MAR$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $MAR$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Mar,
									sum(case when ($APR$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $APR$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Apr,
									sum(case when ($MAY$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $MAY$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) May,
									sum(case when ($JUN$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $JUN$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Jun,
									sum(case when ($JUL$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $JUL$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Jul,
									sum(case when ($AUG$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $AUG$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Aug,
									sum(case when ($SEP$ BETWEEN CP.CYMonthStart AND CP.CYMonthEnD and $SEP$ BETWEEN CC.CYMonthStart AND CC.CYMonthEnd)  THEN CAST(CP.Price AS Decimal(18,4)) ELSE 0 END) Sep
									from TFoodGroup FG
												INNER JOIN TFoodGroupFactor FGF
															ON FGF.FoodGroupId = FG.FoodGroupId
															AND FG.PROGRAMID IN $PROGRAM$
															AND FGF.CYMonthStart <= $CYMonthEnd$ AND FGF.CYMonthEnd >=  $CYMonthStart$ 
												INNER JOIN                                                     
                                                   (
                                                    select temp.CommodityID, temp.Commoditycode, temp.Name, 
                                                           temp.ShortName, temp.MeasureUnit, temp.PackageSize, temp.PackageWeight, temp.PackageWeightUnit                                                  
                                                    from 
                                                    (
                                                      select C2.*
                                                      from TCommodity C2
                                                      inner join TCommodityWhen TCW2
                                                      on TCW2.CYMonthStart<=$CYMonthEnd$ and TCW2.CYMonthEnd>=$CYMonthEnd$
                                                      and C2.CommodityID=TCW2.CommodityID 
                                                      where $CYMonthEnd$>201107 and $CYMonthEnd$<=201109 
                                                      union 
                                                       select C2.*
                                                       from TCommodity C2
                                                       inner join TCommodityWhen TCW2
                                                       on TCW2.CYMonthStart<=$CYMonthEnd$ and TCW2.CYMonthEnd>=$CYMonthEnd$
                                                        and C2.CommodityID=TCW2.CommodityID 
                                                        where $CYMonthEnd$<201107  and  CommodityStatusID in ('A','T')
                                                       union 
                                                       select C2.*
                                                       from TCommodity C2
                                                       inner join TCommodityWhen TCW2
                                                       on TCW2.CYMonthStart<=$CYMonthEnd$ and TCW2.CYMonthEnd>=$CYMonthEnd$
                                                       and C2.CommodityID=TCW2.CommodityID 
                                                        where $CYMonthEnd$>201109  and CommodityStatusID in ('N','T')                                                         
                                                       ) Temp
                                                        
                                                   ) C
												ON C.CommodityId = FGF.CommodityId
												INNER JOIN TCommodityCategory CC
															ON CC.CommodityId = C.CommodityId
															AND CC.CYMonthStart <= $CYMonthEnd$ AND CC.CYMonthEnd >=  $CYMonthStart$ 
															AND CC.ProgramId IN $PROGRAM$
												INNER JOIN TCommodityPrice CP
															ON CP.CommodityId = C.CommodityId
															AND CP.CYMonthStart <= $CYMonthEnd$ AND CP.CYMonthEnd >=  $CYMonthStart$
												INNER JOIN TProgram P
            											ON  P.ProgramId=CC.ProgramId
									GROUP BY FG.FoodGroupCode,C.CommodityCode,C.PackageWeight,C.PackageSize,C.Name,C.ShortName,
									FG.FoodGroupName,CC.ProgramId,C.CommodityId,CC.EntitlementCategoryCode,P.Description
									ORDER BY CC.Programid,C.CommodityCode

			");
		
			
				completedata = completedata.Replace("$OCT$",reportYear-1+"10"); 
				completedata = completedata.Replace("$NOV$",reportYear-1+"11"); 
				completedata = completedata.Replace("$DEC$",reportYear-1+"12");
				completedata = completedata.Replace("$JAN$",reportYear+"01"); 
				completedata = completedata.Replace("$FEB$",reportYear+"02");
				completedata = completedata.Replace("$MAR$",reportYear+"03");
				completedata = completedata.Replace("$APR$",reportYear+"04");
				completedata = completedata.Replace("$MAY$",reportYear+"05");
				completedata = completedata.Replace("$JUN$",reportYear+"06");
				completedata = completedata.Replace("$JUL$",reportYear+"07");
				completedata = completedata.Replace("$AUG$",reportYear+"08");
				completedata = completedata.Replace("$SEP$",reportYear+"09");
				
			if(projectStr=="ALL")
			{
				//completedata = completedata.Replace("$PROGRAM$","('CSFP','FD','FDPIR')");
				completedata = completedata.Replace("$PROGRAM$","('CSFP')");
				completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				DataSet dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());
				BindData(dscompletedata);
				completedata = completedata.Replace("('CSFP')","('FD')");
				//completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				//completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				 dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());
				Jump=0;
				RowJump=0;
				BindData(dscompletedata);
				completedata = completedata.Replace("('FD')","('FDPIR')");
				//completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				//completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				 dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());
				Jump=0;
				RowJump=0;
				BindData(dscompletedata);
			}
			else
			{
				completedata = completedata.Replace("$PROGRAM$","('"+projectStr+"')");
				//completedata = completedata.Replace("$LOCATION$", "AND S.REGIONID='"+dsactive_region.Tables[0].Rows[0][0].ToString().Trim()+"'"); 

				completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				DataSet dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());
				BindData(dscompletedata);
			}
			
				
				
			//BindData(dscompletedata);
			

			
				
			
				
		}



	
	
		private void PriceEntitlementCode(SAWorksheet sheet,DataSet totalData,int j)
		{
			//PRICE/ENTITLEMENT CATEGORY CODE FOR OCTOBER
			if(totalData.Tables[0].Rows[j]["Oct"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,3].Value="";}
			else
			{
				sheet.Cells[13+Jump,3].Value =  totalData.Tables[0].Rows[j]["Oct"];
				sheet.Cells[12+Jump,3].Value=totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
						
			//PRICE/ENTITLEMENT CATEGORY CODE FOR NOVEMBER
			if(totalData.Tables[0].Rows[j]["Nov"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,4].Value ="";}
			else
			{
				sheet.Cells[13+Jump,4].Value =  totalData.Tables[0].Rows[j]["Nov"];
				sheet.Cells[12+Jump,4].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR DECEMBER
			if(totalData.Tables[0].Rows[j]["Dec"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,5].Value="";}
			else
			{
				sheet.Cells[13+Jump,5].Value =  totalData.Tables[0].Rows[j]["Dec"];
				sheet.Cells[12+Jump,5].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR JANUARY
			if(totalData.Tables[0].Rows[j]["Jan"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,6].Value="";}
			else
			{
				sheet.Cells[13+Jump,6].Value =  totalData.Tables[0].Rows[j]["Jan"];
				sheet.Cells[12+Jump,6].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR FEBRUARY
			if(totalData.Tables[0].Rows[j]["Feb"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,7].Value="";}
			else
			{
				sheet.Cells[13+Jump,7].Value =  totalData.Tables[0].Rows[j]["Feb"];
				sheet.Cells[12+Jump,7].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR MARCH
			if(totalData.Tables[0].Rows[j]["Mar"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,8].Value="";}
			else
			{
				sheet.Cells[13+Jump,8].Value =  totalData.Tables[0].Rows[j]["Mar"];
				sheet.Cells[12+Jump,8].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR APRIL
			if(totalData.Tables[0].Rows[j]["Apr"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,9].Value="";}
			else
			{
				sheet.Cells[13+Jump,9].Value =  totalData.Tables[0].Rows[j]["Apr"];
				sheet.Cells[12+Jump,9].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR MAY
			if(totalData.Tables[0].Rows[j]["May"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,10].Value="";}
			else
			{
				sheet.Cells[13+Jump,10].Value =  totalData.Tables[0].Rows[j]["May"];
				sheet.Cells[12+Jump,10].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR JUNE
			if(totalData.Tables[0].Rows[j]["Jun"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,11].Value="";}
			else
			{
				sheet.Cells[13+Jump,11].Value =  totalData.Tables[0].Rows[j]["Jun"];
				sheet.Cells[12+Jump,11].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR JULY
			if(totalData.Tables[0].Rows[j]["Jul"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,12].Value="";}
			else
			{
				sheet.Cells[13+Jump,12].Value =  totalData.Tables[0].Rows[j]["Jul"];
				sheet.Cells[12+Jump,12].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR AUGUST
			if(totalData.Tables[0].Rows[j]["Aug"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,13].Value="";}
			else
			{
				sheet.Cells[13+Jump,13].Value =  totalData.Tables[0].Rows[j]["Aug"];
				sheet.Cells[12+Jump,13].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
			//PRICE/ENTITLEMENT CATEGORY CODE FOR SETEMBER
			if(totalData.Tables[0].Rows[j]["Sep"].ToString().Trim()=="0")
			{sheet.Cells[13+Jump,14].Value="";}
			else
			{
				sheet.Cells[13+Jump,14].Value =  totalData.Tables[0].Rows[j]["Sep"];
				sheet.Cells[12+Jump,14].Value =  totalData.Tables[0].Rows[j]["EntitlementCategoryCode"];
			}
		}//END OF PriceEntitlementCode FUNCTION




		
		private void BindData(DataSet totalData)
		{
			for (int i=0; i<totalData.Tables[0].Rows.Count;i++)
			{				
				if(i==0)
				{
					worksheetCount++;
					
					sheet = createOneSheet(totalData);
					
					//Fiscal Year Title 
					sheet.Cells[3,4].Value =FYHeader;
										
					//Date and Time
					sheet.Cells[1,14].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[2,14].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					
					//Program Title and Sheet Name
					sheet.Cells[4,4].Value = totalData.Tables[0].Rows[i]["Description"];
					sheet.Name = totalData.Tables[0].Rows[i]["ProgramId"].ToString();
					//FoodGroupName
					sheet.Cells[11+Jump,1].Value = totalData.Tables[0].Rows[i]["Name"];
					//FoodGroupShortName
					
					sheet.Cells[12+Jump,1].Value = totalData.Tables[0].Rows[i]["ShortName"];
				
					//PackageSize
					if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==2)
					{sheet.Cells[13+Jump,1].Value = "00" + totalData.Tables[0].Rows[i]["PackageSize"];}
					else if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==1)
					{sheet.Cells[13+Jump,1].Value = "000" + totalData.Tables[0].Rows[i]["PackageSize"];}
					else {sheet.Cells[13+Jump,1].Value = totalData.Tables[0].Rows[i]["PackageSize"];}
					//PackageWeight
					sheet.Cells[13+Jump,2].Value =  totalData.Tables[0].Rows[i]["PackageWeight"];
					//CommodityCode					
					sheet.Cells[11+Jump,3].Value = totalData.Tables[0].Rows[i]["CommodityCode"];
					//FoodGroupCode
					if(totalData.Tables[0].Rows[i]["FoodGroupCode"].ToString().Length==1)
					{sheet.Cells[11+Jump,4].Value = "0" + totalData.Tables[0].Rows[i]["FoodGroupCode"];}
					else {sheet.Cells[11+Jump,4].Value = totalData.Tables[0].Rows[i]["FoodGroupCode"];}

					//FoodGroupName
					sheet.Cells[11+Jump,6].Value = totalData.Tables[0].Rows[i]["FoodGroupName"];

					PriceEntitlementCode(sheet,totalData,i);

					

				}//CLOSING I==0
				else
				{
					
						//Checking of ProgramId changes in DataSet -> If so then create a new sheet
					if(totalData.Tables[0].Rows[i]["ProgramId"].ToString().Trim() != totalData.Tables[0].Rows[i-1]["ProgramId"].ToString().Trim())
					{
						RowJump=0;
						Jump=0;

						worksheetCount++;
						sheet = createOneSheet(totalData);
						//Fiscal Year Title 
						sheet.Cells[3,4].Value =FYHeader;
						//Date and Time
						sheet.Cells[1,14].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
						sheet.Cells[2,14].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
						//Program Title and Sheet Name
						sheet.Cells[4,4].Value = totalData.Tables[0].Rows[i]["Description"];
						sheet.Name = totalData.Tables[0].Rows[i]["ProgramId"].ToString();

						//FoodGroupName
						sheet.Cells[11+Jump,1].Value = totalData.Tables[0].Rows[i]["Name"];
						//FoodGroupShortName
						sheet.Cells[12+Jump,1].Value = totalData.Tables[0].Rows[i]["ShortName"];
						
						//PackageSize
						if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==2)
						{sheet.Cells[13+Jump,1].Value = "00" + totalData.Tables[0].Rows[i]["PackageSize"];}
						else if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==1)
						{sheet.Cells[13+Jump,1].Value = "000" + totalData.Tables[0].Rows[i]["PackageSize"];}
						else {sheet.Cells[13+Jump,1].Value = totalData.Tables[0].Rows[i]["PackageSize"];}
						//PackageWeight
						sheet.Cells[13+Jump,2].Value =  totalData.Tables[0].Rows[i]["PackageWeight"];
						//CommodityCode
						sheet.Cells[11+Jump,3].Value = totalData.Tables[0].Rows[i]["CommodityCode"];
						
						//FoodGroupCode
						
						if(totalData.Tables[0].Rows[i]["FoodGroupCode"].ToString().Length==1)
						{sheet.Cells[11+Jump,4].Value = "0" + totalData.Tables[0].Rows[i]["FoodGroupCode"];}
						else {sheet.Cells[11+Jump,4].Value = totalData.Tables[0].Rows[i]["FoodGroupCode"];}

						//FoodGroupName
						sheet.Cells[11+Jump,6].Value = totalData.Tables[0].Rows[i]["FoodGroupName"];
						
						PriceEntitlementCode(sheet,totalData,i);
							
				
					}
					else
					{
						
						//Jumping to the next Commodity
						Jump=Jump+4;
						//FoodGroupName
						sheet.Cells[11+Jump,1].Value = totalData.Tables[0].Rows[i]["Name"];
						//FoodGroupShortName
						sheet.Cells[12+Jump,1].Value = totalData.Tables[0].Rows[i]["ShortName"];
						
						//PackageSize
						if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==2)
						{sheet.Cells[13+Jump,1].Value = "00" + totalData.Tables[0].Rows[i]["PackageSize"];}
						else if(totalData.Tables[0].Rows[i]["PackageSize"].ToString().Length==1)
						{sheet.Cells[13+Jump,1].Value = "000" + totalData.Tables[0].Rows[i]["PackageSize"];}
						else {sheet.Cells[13+Jump,1].Value = totalData.Tables[0].Rows[i]["PackageSize"];}
						//PackageWeight
						sheet.Cells[13+Jump,2].Value =  totalData.Tables[0].Rows[i]["PackageWeight"];
						//CommodityCode
						sheet.Cells[11+Jump,3].Value = totalData.Tables[0].Rows[i]["CommodityCode"];
						
						//FoodGroupCode
						
						if(totalData.Tables[0].Rows[i]["FoodGroupCode"].ToString().Length==1)
						{sheet.Cells[11+Jump,4].Value = "0" + totalData.Tables[0].Rows[i]["FoodGroupCode"];}
						else {sheet.Cells[11+Jump,4].Value = totalData.Tables[0].Rows[i]["FoodGroupCode"];}

						//FoodGroupName
						sheet.Cells[11+Jump,6].Value = totalData.Tables[0].Rows[i]["FoodGroupName"];
						
						PriceEntitlementCode(sheet,totalData,i);

						
						
					}//closing inner else
				}//closing else
				sheet.Cells[11+RowJump,3].Format.Font.Bold = 1;
				RowJump=RowJump+4;
				
			}//closing for-loop


			

			
			
		}//Closing function BindData

		
	
		private SAWorksheet createOneSheet(DataSet alldata)
		{
			
			if ( worksheetCount > 1)
					//xlApp.Worksheets[worksheetCount-1].Copy();
				xlApp.Worksheets[1].Copy();
				SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
				int totalrows= (alldata.Tables[0].Rows.Count*4)+11;
				for (int rowClear =11; rowClear<totalrows;rowClear++)
				{
					for ( int colClear = 1;colClear <15;colClear++)
					{
						sheet.Cells[rowClear,colClear].Value = "";
					}
				}
			


				
			
				
			
			
			sheet.ShowGridlines = 0;
			return sheet;
		
		}


		private void secondSheetfooter()
		{
			xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
			xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
			xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
		}

		private string GetMonthAbbreviation (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return "JANUARY"; 
				case 2: return "FEBRUARY"; 
				case 3: return "MARCH"; 
				case 4: return "APRIL"; 
				case 5: return "MAY"; 
				case 6: return "JUNE"; 
				case 7: return "JULY"; 
				case 8: return "AUGUST"; 
				case 9: return "SEPTEMBER"; 
				case 10: return "OCTOBER"; 
				case 11: return "NOVEMBER"; 
				case 12: return "DECEMBER"; 
				default: return ""; 
			}
		}

	



		protected override void GetTimeList() 
		{
			
			//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//			string reportHeader = timeStr;
			//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
			//
			//			timeArray = new string[DataColumnNumber];
			//			timeList = "";
			//			for(int i=0;i<DataColumnNumber;i++){
			//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
			//				timeList += timeArray[i] + "," ;
			//			}
			//
			//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}