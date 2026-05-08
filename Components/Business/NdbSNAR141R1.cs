/*
 * SNAR141R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR141R1.cs 2     6/06/13 1:26p Jshi $
 * WIC Farmers Market Nutrition Program
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNAR141R1: NdbReport {
		protected int cyMonth;
		protected string locationId;
		protected string cy;	//store fiscal year
		protected int sheetNumber;
		private const int AGENCY = 2;
		private const int REGION = 1;
		private const string US = "0";

		private const int SA = 1; 
		private const int INDIAN = 2;
		private const int ALL = 3; 
		private int reportYear;
		
		DataSet ds;

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN","DOD"};
		string con = NdbConfiguration.ConnectionString;
		
		bool tt = false;	//region total	
		bool ust =false;	//us total
		

		protected string re;	//region name
		protected string res;	//region shortname
		protected string reid;	//region ID

		protected string prstName;
	
		public NdbSNAR141R1() {
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() {
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR141R1.xlsx",false);
           
			locationId = LocationIn.Replace(",","");
			long type = Convert.ToInt64(locationId);
            //if ( cyMonth < 199810)
            //    oldver = true;
			if(type == 0)
				PutUS();
			else if (type < 0) 
				PutRegion(xlApp,locationId, cyMonth); 
			else 
				PutState(xlApp,locationId, cyMonth);
			
			UStotal(xlApp, cyMonth);
			return xlApp;
		}
			
		private void UStotal(SAExcelApplication xl, int cyMonth)
		{
			tt =true;	//mark for regional total	
			ust =true;	//mark for us total
			PutGroup(xl, SA, US,cyMonth);	//US SA TOTAL	
			tt =true;
			ust =true;
			PutGroup(xl, INDIAN, US,cyMonth);	//US INDIAN TOTAL
			tt =true;
			ust =true;
			PutGroup(xl, ALL, US,cyMonth);	//US TOTAL
		}

		
		//populate each agency
		private void PutState(SAExcelApplication xl, string stateId, int cyMonth) 
		{	
			PutGroup(xl, SA, stateId,cyMonth);	//SA
			DataSet dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRegionN(stateId)); //get region name, shortname and regionId
			reid = dsr.Tables[0].Rows[0].ItemArray.GetValue(1).ToString();
			re = regionName[Convert.ToInt32(reid)+8];
			res = dsr.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
			tt = true;
			PutGroup(xl, SA, reid,cyMonth);	//region SA total
			PutGroup(xl, INDIAN, stateId,cyMonth);	//INDIAN
			tt =true;
			PutGroup(xl, INDIAN, reid,cyMonth);	//region Indian total
			tt =true;
			PutGroup(xl, ALL, reid,cyMonth);	//region total
		} 


		//populate region 
		private void PutRegion(SAExcelApplication xl, string regionId, int cyMonth) 
		{	
			PutGroup(xl, SA, regionId,cyMonth);	//each SA agency in region
			tt =true;
			DataSet dsr2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRegionN2(regionId)); 
			reid = dsr2.Tables[0].Rows[0].ItemArray.GetValue(1).ToString();
			re = regionName[Convert.ToInt32(reid)+8];
			res = dsr2.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
			PutGroup(xl, SA, regionId,cyMonth); 
			PutGroup(xl, INDIAN, regionId,cyMonth);	//each Indian agency in region
			tt =true;
			PutGroup(xl, INDIAN, reid,cyMonth); 
			tt =true;
			PutGroup(xl, ALL, reid,cyMonth);
		} 

		
		//populate US 
		private void PutUS() 
		{ 
			for (int i = -8; i<= -2; i++) 
				PutRegion(xlApp,i.ToString(), cyMonth); 
		} 


		//get region name, shortname and regionId from stateId
		private string GetRegionN(string locationId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select shortname, t1.regionId, Name from tregion t1, (select regionid from tstate where stateid =$lId$) t2 where t1.regionid = t2.regionid
			"); 
			sql.Replace("$lId$", locationId); 
			return sql.ToString();
		} 


		//get region name, shortname from regionId
		private string GetRegionN2(string regionId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select shortname, regionId, Name from tregion where regionid = $lId$			"); 
			sql.Replace("$lId$", regionId); 
			return sql.ToString();
		} 


		//populate each agency data
        private void PutGroup(SAExcelApplication xl, int flag, string locationId, int cyMonth) 
		{ 
			DataSet upds = null; //for update line12 and line13 data
			if (!tt)
				ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetN(locationId,cyMonth,flag)); //get all agency list
			else
			{
				ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(locationId,cyMonth,flag)); 
				upds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(locationId,cyMonth,flag));	//for update the data in line 12,13
			}
			
			DataTable table1 = ds.Tables[0];
			int nRowCount = table1.Rows.Count;
			
			string stName;
			string agencyId; 
			
			double [] A = new double[20];	//store food data
			double [] B = new double[20];	//store NSA data
			double [] C = new double[20];	//store total data
			
			SAWorksheet sheet = null;
			
			if(tt&&!ust)	//region total
			{
				if(flag ==1)	//SA
				{
					sheet = createOneSheet(res + " SA TOT");
					sheet.Cells[3,1].Value = "SA TOTAL " + re;
				}
				if(flag ==2)	//INDIAN
				{
					sheet = createOneSheet(res + " INDIAN TOT");
					sheet.Cells[3,1].Value = "INDIAN TOTAL "  + re;
				}
				if(flag ==3)	//REGION TOTAL
				{
					sheet = createOneSheet(res + " TOT");
					sheet.Cells[3,1].Value = "REGIONAL TOTAL "  + re;
				}
			}

			if(tt&&ust)	//US TOTAL
			{
				if(flag ==1)
				{
					sheet = createOneSheet("NATIONAL SA TOT");
					sheet.Cells[3,1].Value = "NATIONAL TOTAL  SA";
				}
				if(flag ==2)
				{
					sheet = createOneSheet("NATIONAL INDIAN TOT");
					sheet.Cells[3,1].Value = "NATIONAL TOTAL  INDIAN";
				}
				if(flag ==3)
				{
					sheet = createOneSheet("NATIONAL TOT");
					sheet.Cells[3,1].Value = "NATIONAL TOTAL";
				}
			}

			if (nRowCount==0)
			{
				if(tt)
					tt = false;	//reset region total
				if(ust&&(flag == ALL))	//only if US total No data
					sheet.Cells[7,6].Value = "No data found for the selected criteria";			
				if(ust)
					ust =false;	//reset us total
				
				return;
			}
			
			
			if (!tt)
			{

				for(int index = 0; 	index < nRowCount; index ++) //loop for each state or region
				{
					agencyId = (string) table1.Rows[index].ItemArray.GetValue(3); 
					
					if (flag==SA)
						stName = (string) table1.Rows[index].ItemArray.GetValue(2); 
					else
						stName = agencyId;	//INDIAN
					
					if (stName == prstName)
						stName = stName + agencyId;
					
					sheet = createOneSheet(stName);
					sheet.Cells[3,1].Value = "STATE AGENCY  " + table1.Rows[index].ItemArray.GetValue(1);
					sheet.Cells[4,1].Value = "LOC #:  " + table1.Rows[index].ItemArray.GetValue(4);
					sheet.Cells[5,1].Value = "STATE AGENCY 7-DIGIT CODE:  " + table1.Rows[index].ItemArray.GetValue(3);
					prstName = stName;
					A = new double[20];	//reset store food data
					B = new double[20];	//reset store NSA data
					C = new double[20];	//reset store total data
										
					DataSet dsn = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(agencyId,cyMonth,flag)); 
					DataTable tablen = dsn.Tables[0];
					int nRowCountn = tablen.Rows.Count;
					
					for(int index2 = 0; 	index2 < nRowCountn; index2 ++) //populate each agency
					{
						//FOOD(A)

						//Version 03-10 for form 683
						if(reportYear>=2009) 
						{
							//7A Formula Grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")	
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[9,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
							}
                            //8A Backspd to prior year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("8")	//8A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[15,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
							}
							//10A Gross Outlays & Unliq. Oblig
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")	//10A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[17,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
							}
							//11A  Program Income
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("11")	//11A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[12,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
							}
							//13A Recip Share Net Outlays
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("13")	//13A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[18,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
							}
							//16A Backspd from following Year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("16")	//16A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[11,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
							}

							//18bA Fed out against formula grant outlays of prior year(Backspent)
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18b")	//18bA
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[20,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
							}
                            //19A Fed Unliquidated against the formula grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")	//19A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[21,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
							}

                            //20A Fed out and unliq oblig 
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("20")	//20A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[25,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
							}

						}
						//Version 03-98 for form 683
						else if (reportYear>=1999)
						{
							//6A Formula Grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")	
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[9,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
							}
                            //7A Backspd to prior year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")	
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[15,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
							}
							//9A Gross Outlays & Unliq. Oblig
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")	//9A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[17,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
							}
							//10A  Program Income
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")	//10A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[12,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
							}
							//12A Recip Share Net Outlays
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")	//12A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[18,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
							}
                            //15A Backspd from following Year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15")	//15A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[11,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
							}
                            //17bA Fed out against formula grant outlays of prior year(Backspent)
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")	//17bA
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[20,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
							}
							//18A Fed Unliquidated against the formula grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")	//18A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[21,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
							}
							//19A Fed out and unliq oblig 
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")	//19A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[25,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
							}
						}
						//Version 10-94 for form 683
						else 
						{
							//6A Formula Grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")	
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[9,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
							}
							//7bA Backspd to prior year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7b")	//7bA
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[15,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
							}
							//9A Gross Outlays & Unliq. Oblig
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")	//9A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[17,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
							}
							//10A  Program Income
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")	//10A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[12,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
							}
							//12A Recip Share Net Outlays
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")	//12A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[18,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
							}
                            //15bA Backspd from following Year
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15b")	//15bA
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[11,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
							}
                            //17bA Fed out against formula grant outlays of prior year(Backspent)
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")	//17bA
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[20,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
							}
							//18A Fed Unliquidated against the formula grant
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")	//18A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[21,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
							}
                            //19A Fed out and unliq oblig 
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")	//19A
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("A"))
							{
								sheet.Cells[25,6].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
							}
						}
						 				
						A[10] =A[4] + A[6];
						if(A[10]!=0)
							sheet.Cells[13,6].Value = A[10];	//row 2C
				
						A[11]= A[1] + A[10];
						if(A[11]!=0)
							sheet.Cells[14,6].Value = A[11];	//row 3
				
						A[12] = A[3] -A[5];
						if(A[12]!=0)
							sheet.Cells[19,6].Value = A[12];	//row 8
				
						A[13] = A[12] + A[7];
						if(A[13]!=0)
							sheet.Cells[22,6].Value = A[13];	//row 11
				
						if((A[11]-A[2])!=0)
							sheet.Cells[16,6].Value = A[11]-A[2];	//row 5
						if(A[1]==A[13])
						{
							sheet.Cells[23,6].Value = null;
							sheet.Cells[24,6].Value = null;
						}
						if((A[1] - A[13])<0)
						{
							sheet.Cells[24,6].Value = A[13] - A[1];	//row 13
							sheet.Cells[23,6].Value = null;
						}
						if((A[1] - A[13])>0)
						{
							sheet.Cells[23,6].Value = A[1] - A[13];	//row 12
							sheet.Cells[24,6].Value = null;
						}
				
						if(A[1]!=0&&A[13]!=0)
							sheet.Cells[26,6].Value = A[13]/A[1];	//row 15

						//NSA(B)

						//Version 03-10 for form 683
						if(reportYear>=2009) 
						{
							//7B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[9,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
							}
							//8B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("8")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[15,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
							}
							//10B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[17,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
							}
							//11B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("11")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[12,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
							}
							//13B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("13")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[18,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
							}
                            //16B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("16")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[11,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
							}
                            //18bB
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[20,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
							}
                            //19B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[21,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
							}
                            //20B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("20")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[25,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
							}
						}
					    //Version 03-98 for form 683
						else if (reportYear>=1999) 
						{
							//6B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[9,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
							}
							//7B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[15,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
							}
							//9B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[17,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
							}
							//10B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[12,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
							}
							//12B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[18,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
							}
							//15B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[11,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
							}
                            //17bB
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[20,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
							}
                            //18B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[21,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
							}
                            //19B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[25,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
							}
						}

						//Version 10-94 for form 683
						else 
						{
							//6B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[9,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
							}
							//7bB
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[15,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
							}
							//9B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[17,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
							}
                            //10B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[12,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
							}
                            //12B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[18,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
							}
                            //15bB
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[11,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
							}
                            //17bB
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[20,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
							}
							//18B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[21,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
							}
                            //19B
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("B"))
							{
								sheet.Cells[25,8].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
							}
						}
						B[10] =B[4] + B[6];
						if(B[10]!=0)
							sheet.Cells[13,8].Value = B[10];
						B[11]= B[1] + B[10];
						if(B[11]!=0)
							sheet.Cells[14,8].Value = B[11];
						B[12] = B[3] -B[5];
						if(B[12]!=0)
							sheet.Cells[19,8].Value = B[12];
						B[13] = B[12] + B[7];
						if(B[13]!=0)
							sheet.Cells[22,8].Value = B[13];
						if((B[11]-B[2])!=0)
							sheet.Cells[16,8].Value = B[11]-B[2];
						if(B[1]==B[13])
						{
							sheet.Cells[23,8].Value = null;
							sheet.Cells[24,8].Value = null;
						}
						if((B[1] - B[13])>0)
						{
							sheet.Cells[23,8].Value = B[1] - B[13];
							sheet.Cells[24,8].Value = null;
						}
						if((B[1] - B[13])<0)
						{
							sheet.Cells[24,8].Value = B[13] - B[1];
							sheet.Cells[23,8].Value = null;
						}
				
						//TOTAL(C)

                        //Version 03-10 for form 683
						if(reportYear>=2009)
						{
							//7C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[9,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
							}

							//8C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("8")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[15,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
							}

							//10C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[17,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
							}

							//11C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("11")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[12,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
							}

							//13C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("13")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[18,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
							}
							//16C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("16")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[11,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
							}

							//18bC
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[20,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
							}

							//19C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[21,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
							}

                            //20C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("20")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[25,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
							}
						}
						else if (reportYear>=1999) 
						{

							//6C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[9,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
							}
                            //7C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[15,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
							}

							//9C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[17,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
							}

							//10C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[12,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
							}
                            //12C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[18,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
							}

							//15C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[11,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
							}

							//17bC
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[20,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
							}

							//18C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[21,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
							}

							//19C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[25,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
							}
						}
						else 
						{
							//6C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("6")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[9,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
							}

							//7bC
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("7b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[15,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
							}

							//9C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("9")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[17,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
							}

							//10C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("10")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[12,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
							}

							//12C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("12")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[18,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
							}

							//15bC
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("15b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[11,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
							}

							//17bC
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("17b")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[20,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
							}

							//18C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("18")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[21,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
							}

							//19C
							if (tablen.Rows[index2].ItemArray.GetValue(0).Equals("19")
								&&tablen.Rows[index2].ItemArray.GetValue(1).Equals("C"))
							{
								sheet.Cells[25,10].Value = tablen.Rows[index2].ItemArray.GetValue(3);
								C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
							}
						}																																																	
						
						C[10] =C[4] + C[6];
						if(C[10]!=0)
							sheet.Cells[13,10].Value = C[10];
						C[11]= C[1] + C[10];
						if(C[11]!=0)
							sheet.Cells[14,10].Value = C[11];
						C[12] = C[3] -C[5];
						if(C[12]!=0)
							sheet.Cells[19,10].Value = C[12];
						C[13] = C[12] + C[7];
						if(C[13]!=0)
							sheet.Cells[22,10].Value = C[13];
						if((C[11]-C[2])!=0)
							sheet.Cells[16,10].Value = C[11]-C[2];
						if(C[1]==C[13])
						{
							sheet.Cells[23,10].Value = null;
							sheet.Cells[24,10].Value = null;
						}
						if((C[1] - C[13])>0)
						{
							sheet.Cells[23,10].Value = C[1] - C[13];
							sheet.Cells[24,10].Value = null;
						}
						if((C[1] - C[13])<0)
						{
							sheet.Cells[24,10].Value = C[13] - C[1];
							sheet.Cells[23,10].Value = null;
						}
					} 
				}
			}
			else //populate regional and US total
			for(int index = 0; 	index < nRowCount; index ++) //loop for region and US total
			{
				//FOOD(A)

				 //Version 10-03 for form 683
				if(reportYear>=2009) 
				{

					//7A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")	//7A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[9,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
					}

					//8A					
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("8")	//8A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[15,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
					}

					//10A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")	//10A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[17,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
					}

					//11A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("11")	//11A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[12,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
					}

					//13A

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("13")	//13A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[18,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
					}

					//16A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("16")	//16A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[11,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
					}

					//18bA
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18b")	//18bA
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[20,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
					}


					//19A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")	//19A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[21,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
					}

					//20A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("20")	//20A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[25,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
					}

				}

				 //Version 03-98 for form 683
				else if (reportYear>=1999)
				{

					//6A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")	//6A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[9,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
					}
					
					//7A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")	//7A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[15,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
					}

					//9A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")	//9A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[17,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
					}
					//10A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")	//10A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[12,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
					}
                    //12A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")	//12A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[18,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
					}

					//15A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15")	//15A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[11,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
					}

					//17bA
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bA
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[20,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
					}

					//18A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")	//18A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[21,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
					}
                    //19A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")	//19A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[25,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
					}

				}

				 //Version 10-94 for form 683
				else 
				{
					//6A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")	//6A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[9,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[1] = (Convert.ToDouble(sheet.Cells[9,6].Value));
					}

					//7bA
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7b")	//7bA
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[15,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[2] = (Convert.ToDouble(sheet.Cells[15,6].Value));
					}
                    //9A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")	//9A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[17,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[3] = (Convert.ToDouble(sheet.Cells[17,6].Value));
					}

					//10A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")	//10A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[12,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[4] = (Convert.ToDouble(sheet.Cells[12,6].Value));
					}

					//12A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")	//12A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[18,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[5] = (Convert.ToDouble(sheet.Cells[18,6].Value));
					}

					//15bA
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15b")	//15bA
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[11,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[6] = (Convert.ToDouble(sheet.Cells[11,6].Value));
					}

					//17bA
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bA
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[20,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[7] = (Convert.ToDouble(sheet.Cells[20,6].Value));
					}
                    //18A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")	//18A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[21,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[8] = (Convert.ToDouble(sheet.Cells[21,6].Value));
					}
					//19A
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")	//19A
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("A"))
					{
						sheet.Cells[25,6].Value = table1.Rows[index].ItemArray.GetValue(3);
						A[9] = (Convert.ToDouble(sheet.Cells[25,6].Value));
					}
				}
																																																		
				A[10] =A[4] + A[6];
				if(A[10]!=0)
					sheet.Cells[13,6].Value = A[10];	//row 2C
				
				A[11]= A[1] + A[10];
				if(A[11]!=0)
					sheet.Cells[14,6].Value = A[11];	//row 3
				
				A[12] = A[3] -A[5];
				if(A[12]!=0)
					sheet.Cells[19,6].Value = A[12];	//row 8
				
				A[13] = A[12] + A[7];
				if(A[13]!=0)
					sheet.Cells[22,6].Value = A[13];	//row 11
				
				if((A[11]-A[2])!=0)
					sheet.Cells[16,6].Value = A[11]-A[2];	//row 5
				if(A[1]==A[13])
				{
					sheet.Cells[23,6].Value = null;
					sheet.Cells[24,6].Value = null;
				}
				if((A[1] - A[13])<0)
				{
					sheet.Cells[24,6].Value = A[13] - A[1];	//row 13
					sheet.Cells[23,6].Value = null;
				}
				if((A[1] - A[13])>0)
				{
					sheet.Cells[23,6].Value = A[1] - A[13];	//row 12
					sheet.Cells[24,6].Value = null;
				}
				
				if(A[1]!=0&&A[13]!=0)
					sheet.Cells[26,6].Value = A[13]/A[1];	//row 15

				//NSA(B)
				//Version 10-03 for form 683
				if(reportYear>=2009)
				{
					//7B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[9,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
					}
					//8B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("8")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[15,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
					}

					//10B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[17,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
					}

					//11B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("11")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[12,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
					}                  
                    //13B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("13")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[18,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
					}
                    //16B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("16")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[11,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
					}
                    //18bB
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[20,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
					}

					//19B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[21,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
					}

					//20B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("20")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[25,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
					}

				}
				//Version 03-98 for form 683
				else if (reportYear>=1999)
				{
					//6B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[9,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
					}
					//7B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[15,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
					}

					//9B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[17,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
					}

					//10B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[12,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
					}

					//12B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[18,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
					}
                    //15B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[11,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
					}

					//17bB
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[20,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
					}

					//18B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[21,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
					}
                    
                    //19B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[25,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
					}


				}

				 //Version 10-94 for form 683
				else 
				{
					//6B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[9,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[1] = (Convert.ToDouble(sheet.Cells[9,8].Value));
					}

					//7bB
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[15,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[2] = (Convert.ToDouble(sheet.Cells[15,8].Value));
					}
                    //9B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[17,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[3] = (Convert.ToDouble(sheet.Cells[17,8].Value));
					}

					//10B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[12,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[4] = (Convert.ToDouble(sheet.Cells[12,8].Value));
					}

					//12B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[18,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[5] = (Convert.ToDouble(sheet.Cells[18,8].Value));
					}

					//15bB
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[11,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[6] = (Convert.ToDouble(sheet.Cells[11,8].Value));
					}

					//17bB
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[20,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[7] = (Convert.ToDouble(sheet.Cells[20,8].Value));
					}

					//18B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[21,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[8] = (Convert.ToDouble(sheet.Cells[21,8].Value));
					}

					//19B
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("B"))
					{
						sheet.Cells[25,8].Value = table1.Rows[index].ItemArray.GetValue(3);
						B[9] = (Convert.ToDouble(sheet.Cells[25,8].Value));
					}
				}																												
				B[10] =B[4] + B[6];
				if(B[10]!=0)
					sheet.Cells[13,8].Value = B[10];
				B[11]= B[1] + B[10];
				if(B[11]!=0)
					sheet.Cells[14,8].Value = B[11];
				B[12] = B[3] -B[5];
				if(B[12]!=0)
					sheet.Cells[19,8].Value = B[12];
				B[13] = B[12] + B[7];
				if(B[13]!=0)
					sheet.Cells[22,8].Value = B[13];
				if((B[11]-B[2])!=0)
					sheet.Cells[16,8].Value = B[11]-B[2];
				if(B[1]==B[13])
				{
					sheet.Cells[23,8].Value = null;
					sheet.Cells[24,8].Value = null;
				}
				if((B[1] - B[13])>0)
				{
					sheet.Cells[23,8].Value = B[1] - B[13];
					sheet.Cells[24,8].Value = null;
				}
				if((B[1] - B[13])<0)
				{
					sheet.Cells[24,8].Value = B[13] - B[1];
					sheet.Cells[23,8].Value = null;
				}
				
				//TOTAL(C)

				//version 10-03 for form 683
				if(reportYear>=2009)
				{
					//7C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[9,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
					}

					//8C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("8")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[15,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
					}

					//10C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[17,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
					}

					//11C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("11")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[12,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
					}

                    //13C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("13")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[18,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
					}
					//16C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("16")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[11,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
					}

					//18bC
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[20,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
					}
                    //19C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[21,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
					}

					//20C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("20")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[25,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
					}
				}
				//version 03-98 for form 683
				else if (reportYear>=1999)
				{
					//6C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[9,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
					}

					//7C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[15,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
					}

					//9C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[17,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
					}
                    //10C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[12,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
					}

					//12C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[18,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
					}
                    //15C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[11,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
					}
                    //17bC
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[20,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
					}

					//18C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[21,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
					}
                    //19C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[25,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
					}
				}
				//version 10-94 for form 683
				else 
				{
					//6C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("6")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[9,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[1] = (Convert.ToDouble(sheet.Cells[9,10].Value));
					}
                    //7bC
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("7b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[15,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[2] = (Convert.ToDouble(sheet.Cells[15,10].Value));
					}

					//9C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("9")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[17,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[3] = (Convert.ToDouble(sheet.Cells[17,10].Value));
					}
                    //10C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("10")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[12,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[4] = (Convert.ToDouble(sheet.Cells[12,10].Value));
					}

					//12C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("12")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[18,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[5] = (Convert.ToDouble(sheet.Cells[18,10].Value));
					}

					//15bC
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("15b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[11,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[6] = (Convert.ToDouble(sheet.Cells[11,10].Value));
					}

					//17bC
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("17b")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[20,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[7] = (Convert.ToDouble(sheet.Cells[20,10].Value));
					}
                    //18C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("18")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[21,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[8] = (Convert.ToDouble(sheet.Cells[21,10].Value));
					}

					//19C
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("19")
						&&table1.Rows[index].ItemArray.GetValue(1).Equals("C"))
					{
						sheet.Cells[25,10].Value = table1.Rows[index].ItemArray.GetValue(3);
						C[9] = (Convert.ToDouble(sheet.Cells[25,10].Value));
					}
				
				}
																																													
				C[10] =C[4] + C[6];
				if(C[10]!=0)
					sheet.Cells[13,10].Value = C[10];
				C[11]= C[1] + C[10];
				if(C[11]!=0)
					sheet.Cells[14,10].Value = C[11];
				C[12] = C[3] -C[5];
				if(C[12]!=0)
					sheet.Cells[19,10].Value = C[12];
				C[13] = C[12] + C[7];
				if(C[13]!=0)
					sheet.Cells[22,10].Value = C[13];
				if((C[11]-C[2])!=0)
					sheet.Cells[16,10].Value = C[11]-C[2];
				if(C[1]==C[13])
				{
					sheet.Cells[23,10].Value = null;
					sheet.Cells[24,10].Value = null;
				}
				if((C[1] - C[13])>0)
				{
					sheet.Cells[23,10].Value = C[1] - C[13];
					sheet.Cells[24,10].Value = null;
				}
				if((C[1] - C[13])<0)
				{
					sheet.Cells[24,10].Value = C[13] - C[1];
					sheet.Cells[23,10].Value = null;
				}
			}

			if(tt||ust)
			{
				double d12ar=0;	//store line12A
				double d13ar=0;	//store line13A
                double [] D;	//for A
				double d12br=0;	//store line12B
				double d13br=0;	//store line13B
				double [] E;	//for B
				double d12cr=0;	//store line12C
				double d13cr=0;	//store line13C
				double [] F;	//for C
				
				DataTable table2 = upds.Tables[0];
				int nRowCount2 = table2.Rows.Count;
				
				if (nRowCount2==0)
				{
					tt = false;		//reset for region total
					ust = false;	//reset for US total
					return;
				}
				
				string oagencyId="";	//initial 
				
				for(int index2 = 0; index2 < nRowCount2; index2 ++) 
				{
					agencyId = (string) table2.Rows[index2].ItemArray.GetValue(4); 
					
					if(!oagencyId.Equals(agencyId))
					{
						D = new double[7];	//reset
						E = new double[7];
						F = new double[7];
						for(int index = 0; 	index < nRowCount2; index ++)
						{
							if(reportYear>=2009)
							{
								//7A
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("7")	//7A
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

								//10A	
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("10")	//10A	
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

								//13A
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("13")	//13A
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

								//18bA
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bA
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));


                                //7B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("7")	//7B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//10B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("10")	//10B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//13B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("13")	//13B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//18bB
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("18b")	//18bB
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

								//7C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("7")	//7C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//10C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("10")	//10C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//13C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("13")	//13C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//18bC
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("18b")	//18bC
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
							}
							else 
							{
								//6A
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("6")	//6A
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
                                //9A
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("9")	//9A	
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
								//12A
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("12")	//12A
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

								//17bA
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bA
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("A")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									D[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));


                                //6B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("6")	//6B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//9B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("9")	//9B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//12B
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("12")	//12B
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//17bB
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bB
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("B")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									E[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));

                                //6C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("6")	//6C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[1] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//9C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("9")	//9C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[2] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//12C
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("12")	//12C
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[3] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
								//17bC
								if (table2.Rows[index].ItemArray.GetValue(0).Equals("17b")	//17bC
									&&table2.Rows[index].ItemArray.GetValue(1).Equals("C")
									&&table2.Rows[index].ItemArray.GetValue(4).Equals(agencyId))
									F[4] = Convert.ToDouble(table2.Rows[index].ItemArray.GetValue(3));
							
							}																																																														
							
						}
						
						D[5] = D[1]-D[2]+D[3]-D[4];	//line1 minus line11(A)
						if(D[5] >0)
							d12ar =d12ar + D[5];
						else 
							d13ar =d13ar + D[5];
						
						E[5] = E[1]-E[2]+E[3]-E[4];
						if(E[5] >0)
							d12br =d12br + E[5];
						else 
							d13br =d13br + E[5];
						
						F[5] = F[1]-F[2]+F[3]-F[4];
						if(F[5] >0)
							d12cr =d12cr + F[5];
						else 
							d13cr =d13cr + F[5];
						
						oagencyId = agencyId;
					}
				}
				
				if(d12ar!=0)
					sheet.Cells[23,6].Value = d12ar;	//update line12(A)
				if(d13ar!=0)
					sheet.Cells[24,6].Value = -d13ar;	//update line13(A)
				if(d12br!=0)
					sheet.Cells[23,8].Value = d12br;
				if(d13br!=0)
					sheet.Cells[24,8].Value = -d13br;
				if(d12cr!=0)
					sheet.Cells[23,10].Value = d12cr;
				if(d13cr!=0)
					sheet.Cells[24,10].Value = -d13cr;

				tt = false;	//reset region total
				ust =false;	//reset us total
			}
			
		} 
	


		private SAWorksheet createOneSheet(string sheetname) 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;

			sheet.Name = sheetname;
			sheet.Cells[40,7].Value = "Page" + sheetNumber;
			sheet.Cells[4,4].Value = "FOR FISCAL YEAR  " + cy;
			sheet.Cells[1,12].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,12].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			clear(sheet);
			return sheet; 
		}
	
		
		private void clear(SAWorksheet sheet) 
		{
			sheet.Cells[3,1].ClearContents();
			sheet.Cells[4,1].ClearContents();
			sheet.Cells[5,1].ClearContents();
			for ( int row = 9; row <= 26; row++) 
			{ 
				sheet.Cells[row,6].ClearContents();
				sheet.Cells[row,8].ClearContents();
				sheet.Cells[row,10].ClearContents();
			} 
		}

		

		private string GetData(string locationId, int cyMonth, int flag) {

			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc2.columnnumber, fc1.*
				from (
				select z1.formcellid, z1.cellvalue,z2.agencyid, Z2.LOC, z2.regionid,z2.name, z2.shortname 
				from tsubmissiondata683 z1, (select a1.submissionid, a2.agencyid, a2.LOC, a2.regionid, 
					a2.name, a2.shortname, a2.revision from tsubmission683 a1, 
					(SELECT w.AGENCYID, w.LOC, w.REGIONID, w.NAME, w.SHORTNAME, 
						MAX(w.REVISION) REVISION FROM 
						(select t1.revision,t1.statusid, t2.* from tsubmission683 t1,
						(SELECT R.REGIONID, TA.Name, ST.SHORTName, TA.AgencyId, LL.Letterofcreditnumber LOC
						FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '683' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
							$FL$
						) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
							INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
							INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
							left JOIN TLETTEROFCREDIT  LL ON LL.Agencyid = M.AGENCYID AND
						LL.Programid = 'WIC-FMNP' and LL.CYMONTHSTART < = $CM$ AND LL.CYMONTHEND >= $CM$
						$AGENCYID$
					) t2 where t1.agencyid = t2.agencyid and
					t1.forcymonth = $CM$ and t1.statusid ='p' and 
					t1.submissiontypeID ='CLOSE') w Group by 
					w.AGENCYID, w.LOC, w.REGIONID, w.NAME, w.shortNAME) a2
					where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
					a1.forcymonth = $CM$ and a1.statusid ='p' and a1.submissiontypeID ='CLOSE') z2
					where z1.submissionid = z2.submissionid) fc1,
					TFormcell fc2 where fc1.formcellid = fc2.formcellid 
					order by fc1.regionid, fc1.agencyid
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(flag ==1)
				sql.Replace("$FL$", "and substring(agencyid,3,2)!='99'");
			if(flag ==2)
				sql.Replace("$FL$", "and substring(agencyid,3,2)='99'");
			else
				sql.Replace("$FL$", "");
			
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE TA.AGENCYID =" + "'" + locationId + "'"); 
			
			return sql.ToString();
		} 



		private string GetN(string locationId, int cyMonth, int flag) 
		{

			StringBuilder sql = new StringBuilder(@" 
				SELECT R.REGIONID, TA.Name, ST.SHORTName, TA.AgencyId, LL.Letterofcreditnumber LOC
						FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '683' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
							$FL$
						) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
							INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
							INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
							left JOIN TLETTEROFCREDIT  LL ON LL.Agencyid = M.AGENCYID AND
						LL.Programid = 'WIC-FMNP' and LL.CYMONTHSTART < = $CM$ AND LL.CYMONTHEND >= $CM$
						$AGENCYID$
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(flag ==1)
				sql.Replace("$FL$", "and substring(agencyid,3,2)!='99'");
			if(flag ==2)
				sql.Replace("$FL$", "and substring(agencyid,3,2)='99'");
			else
				sql.Replace("$FL$", "");
			
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			
			string temp = sql.ToString();
			return sql.ToString();
		} 

		private string GetTotalData(string locationId, int cyMonth, int flag) 
		{

			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc2.columnnumber, fc1.*
				from (select formcellid, sum(cellvalue) sumcellvalue from(
					select z1.formcellid, z1.cellvalue from 
						tsubmissiondata683 z1, 
							(select a1.submissionid, a2.agencyid,a2.revision
							from tsubmission683 a1, (SELECT w.AGENCYID, MAX(w.REVISION) REVISION FROM 
							(select t1.revision, t2.* from tsubmission683 t1,(SELECT TA.AgencyId 
							FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '683' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd 
							$FL$
							) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
								INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
								INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
								$AGENCYID$
				) t2 where t1.agencyid = t2.agencyid and
				t1.forcymonth = $CM$ and t1.statusid ='p' and t1.submissiontypeID ='CLOSE') w gROUP BY 
				w.AGENCYID) a2
				where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
				a1.forcymonth = $CM$ and a1.statusid ='p' and a1.submissiontypeID ='CLOSE') z2
				where z1.submissionid = z2.submissionid ) N group by formcellid ) fc1,
				TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				ORDER BY ROWNUMBER, columnnumber
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(flag ==1)
				sql.Replace("$FL$", "and substring(agencyid,3,2)!='99'");
			if(flag == 2)
				sql.Replace("$FL$", "and substring(agencyid,3,2)='99'");
			if(flag == 3)
				sql.Replace("$FL$", "");
			
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			
			return sql.ToString();
		} 

		
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = (string)timeIn[0];	//fisical year
			reportYear=Convert.ToInt32(cy);
			cyMonth = Convert.ToInt32(cy + "09");	//forcymonth

		}


		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}

	}
}
