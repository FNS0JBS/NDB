/*
 * SNAR143R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR143R1.cs 2     6/06/13 1:31p Jshi $
 * WIC Farmers Market Nutrition Program Report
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

	public class NdbSNAR143R1: NdbReport {
		protected int cyMonth;
		protected string locationId;
		protected string cy;	//store fiscal year
		protected int sheetNumber;
		private const int AGENCY = 2;
		private const int REGION = 1;
		private const string US = "0";
		
		DataSet ds;
		private string[] reName = {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO","DOD"};
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN","DOD"};
		string con = NdbConfiguration.ConnectionString;
		
		bool tt = false;	//region total	
		bool ust =false;	//us total
		

		protected string re= " ";	//region name
		protected string res;	//region shortname
		protected string reid = "";

		protected string prstName;

		public NdbSNAR143R1() {
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() {
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR143R1.xlsx",false);
			
			locationId = LocationIn.Replace(",","");
			long type = Convert.ToInt64(locationId);
			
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
			
			ust =true;	//mark for us total
			PutGroup(xl, US,cyMonth);	//US SA TOTAL	
			
		}

		
		//populate each agency
		private void PutState(SAExcelApplication xl, string stateId, int cyMonth) 
		{	
			PutGroup(xl, stateId,cyMonth);	//SA
			tt = true;
			if(reid.Equals(""))		//for no data in State
			{
				DataSet ren = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRegionN(stateId)); //get regional name
				DataTable tabler = ren.Tables[0];
				reid = tabler.Rows[0].ItemArray.GetValue(1).ToString();
				res = reName[8+ Convert.ToInt32(reid)];
			}

			PutGroup(xl, reid,cyMonth);	//region total
		} 


		//populate region 
		private void PutRegion(SAExcelApplication xl, string regionId, int cyMonth) 
		{	
			PutGroup(xl,regionId,cyMonth);	//each SA agency in region
			tt =true;
			res = reName[8+ Convert.ToInt32(regionId)];
			PutGroup(xl,regionId,cyMonth);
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


	//populate each agency data
        private void PutGroup(SAExcelApplication xl, string locationId, int cyMonth) 
		{ 
			if (!tt&&!ust)
				ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetN(locationId,cyMonth)); 
			
			else
            {
                if(Convert.ToInt32(cy)>1997)
				ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(locationId,cyMonth)); 
                else
                    ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalDatafor94(locationId, cyMonth)); 
             }
				
			DataTable table1 = ds.Tables[0];
			int nRowCount = table1.Rows.Count;

			string stName = null;
			string agencyId; 
			
			SAWorksheet sheet= null;
			
			
			if(tt)	//region total
			{
				sheet = createOneSheet(res);
				sheet.Cells[2,1].Value = "Region:";
				sheet.Cells[2,2].Value = regionName[8+ Convert.ToInt32(locationId)];
			}

			if(ust)	//US TOTAL
			{
				
				sheet = createOneSheet("NATIONAL");
				sheet.Cells[2,2].Value = "NATIONAL ";
			}

			if (nRowCount==0)
			{
				if(tt)
				{
					tt = false;	//reset region total
					sheet.Cells[2,1].Value = "Region:";
					sheet.Cells[2,2].Value = regionName[8+ Convert.ToInt32(locationId)];
				}
				else if(ust)
					sheet.Cells[5,1].Value = "No data found for the selected criteria";		
								
				return;
			}
			
			
			if(!tt&&!ust)
			{
				for(int index2 = 0; index2 < nRowCount; index2++)	//loop for each State
				{
					agencyId = (string) table1.Rows[index2].ItemArray.GetValue(3); 
					if(agencyId.Substring(2,2).Equals("99"))
						stName = agencyId;
					else 
						stName = (string) table1.Rows[index2].ItemArray.GetValue(4);
					
					if (stName == prstName)
						stName = stName + agencyId;

					sheet = createOneSheet(stName);
					reid = table1.Rows[index2].ItemArray.GetValue(0).ToString();
					res = reName[8 + Convert.ToInt32(reid)];
					sheet.Cells[2,1].Value = "Region:";
					sheet.Cells[2,2].Value = regionName[8+ Convert.ToInt32(reid)];
					sheet.Cells[3,1].Value = "State:";
					sheet.Cells[3,2].Value = table1.Rows[index2].ItemArray.GetValue(2);
					sheet.Cells[4,1].Value = "Agency:";
					sheet.Cells[4,2].Value = table1.Rows[index2].ItemArray.GetValue(3) + "   " + table1.Rows[index2].ItemArray.GetValue(1);
					//string stateidn = table1.Rows[index2].ItemArray.GetValue(5).ToString(); 
					prstName = stName;
                    DataSet dsn ;

                    if(Convert.ToInt32(cy)>1997)
                       dsn = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(agencyId,cyMonth)); //each agency data
                    else
                        dsn = SqlAccess.ExecuteDataset(con, CommandType.Text, GetDatafor94(agencyId, cyMonth)); //each agency data
					DataTable tablen = dsn.Tables[0];
					int nRowCountn = tablen.Rows.Count;
					
					for(int index = 0; 	index < nRowCountn; index ++)	//loop for populate each agency
					{
                        if (Convert.ToInt32(cy) > 1997)
                        {
                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("1"))

                                sheet.Cells[7, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("2"))

                                sheet.Cells[8, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("3"))

                                sheet.Cells[9, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("4"))

                                sheet.Cells[10, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("5"))

                                sheet.Cells[11, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("6"))

                                sheet.Cells[12, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("7"))

                                sheet.Cells[14, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("8"))

                                sheet.Cells[18, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("9"))

                                sheet.Cells[19, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("10"))

                                sheet.Cells[20, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("11"))

                                sheet.Cells[21, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("12"))

                                sheet.Cells[24, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("13"))

                                sheet.Cells[28, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("14"))

                                sheet.Cells[29, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("15"))

                                sheet.Cells[30, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("16"))

                                sheet.Cells[33, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).Equals("17"))

                                sheet.Cells[34, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (!String.IsNullOrEmpty(sheet.Cells[33, 8].Value.ToString()) && !String.IsNullOrEmpty(sheet.Cells[34, 8].Value.ToString()))
                                sheet.Cells[35, 8].Value = 100 * Convert.ToDouble(sheet.Cells[34, 8].Value) / Convert.ToDouble(sheet.Cells[33, 8].Value);
                        }
                        else
                        {
                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20036"))

                                sheet.Cells[7, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20037"))

                                sheet.Cells[8, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20038"))

                                sheet.Cells[9, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20040"))

                                sheet.Cells[10, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20041"))

                                sheet.Cells[11, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20042"))

                                sheet.Cells[12, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20043"))

                                sheet.Cells[14, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20049"))

                                sheet.Cells[18, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20050"))

                                sheet.Cells[19, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("2004748"))

                                sheet.Cells[20, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20051"))

                                sheet.Cells[21, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("2004251"))

                                sheet.Cells[24, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20013"))

                                sheet.Cells[28, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20014"))

                                sheet.Cells[29, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20015"))

                                sheet.Cells[30, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20016"))

                                sheet.Cells[33, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("20017"))

                                sheet.Cells[34, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);


                            if (tablen.Rows[index].ItemArray.GetValue(0).ToString().Equals("2001617"))
                                sheet.Cells[35, 8].Value = tablen.Rows[index].ItemArray.GetValue(2);
                        }
					} 
				}
			}
			
			else	//populate regional and US total
			{
				for(int index = 0; 	index < nRowCount; index ++) 
				{
                    if (Convert.ToInt32(cy) > 1997)
                    {
                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("1"))

                            sheet.Cells[7, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("2"))

                            sheet.Cells[8, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("3"))

                            sheet.Cells[9, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("4"))

                            sheet.Cells[10, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("5"))

                            sheet.Cells[11, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("6"))

                            sheet.Cells[12, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("7"))

                            sheet.Cells[14, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("8"))

                            sheet.Cells[18, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("9"))

                            sheet.Cells[19, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("10"))

                            sheet.Cells[20, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("11"))

                            sheet.Cells[21, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("12"))

                            sheet.Cells[24, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("13"))

                            sheet.Cells[28, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("14"))

                            sheet.Cells[29, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("15"))

                            sheet.Cells[30, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("16"))

                            sheet.Cells[33, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).Equals("17"))

                            sheet.Cells[34, 8].Value = table1.Rows[index].ItemArray.GetValue(2);

                        if (!String.IsNullOrEmpty(sheet.Cells[33, 8].Value.ToString()) && !String.IsNullOrEmpty(sheet.Cells[34, 8].Value.ToString()))
                            sheet.Cells[35, 8].Value = 100 * Convert.ToDouble(sheet.Cells[34, 8].Value) / Convert.ToDouble(sheet.Cells[33, 8].Value);
                    }
                    else
                    {
                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20036"))

                            sheet.Cells[7, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20037"))

                            sheet.Cells[8, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20038"))

                            sheet.Cells[9, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20040"))

                            sheet.Cells[10, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20041"))

                            sheet.Cells[11, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20042"))

                            sheet.Cells[12, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20043"))

                            sheet.Cells[14, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20049"))

                            sheet.Cells[18, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20050"))

                            sheet.Cells[19, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("2004748"))

                            sheet.Cells[20, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20051"))

                            sheet.Cells[21, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("2004251"))

                            sheet.Cells[24, 8].Value = table1.Rows[index].ItemArray.GetValue(2);

                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20013"))

                            sheet.Cells[28, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20014"))

                            sheet.Cells[29, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20015"))

                            sheet.Cells[30, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20016"))

                            sheet.Cells[33, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("20017"))

                            sheet.Cells[34, 8].Value = table1.Rows[index].ItemArray.GetValue(2);


                        if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals("2001617"))
                            sheet.Cells[35, 8].Value = table1.Rows[index].ItemArray.GetValue(2);
                    }
				} 
			}
			
			if(tt)
				tt = false;	//reset region total
			
			
		} 
	


		private SAWorksheet createOneSheet(string sheetname) 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;

			sheet.Name = sheetname;
			sheet.Cells[40,8].Value = "Page" + sheetNumber;
			sheet.Cells[3,5].Value = "FOR FISCAL YEAR  " + cy;
			sheet.Cells[1,12].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,12].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToLongTimeString();
			sheet.Cells[6,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);	//draw dash line
			sheet.Cells[17,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[17,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[27,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[27,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[32,5].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[32,6].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[32,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			sheet.Cells[32,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			clear(sheet);
			return sheet; 
		}
	
		
		private void clear(SAWorksheet sheet) 
		{
			sheet.Cells[3,1].ClearContents();
			sheet.Cells[4,1].ClearContents();
			sheet.Cells[3,2].ClearContents();
			sheet.Cells[4,2].ClearContents();
			sheet.Cells[7,8].ClearContents();
			sheet.Cells[8,8].ClearContents();
			sheet.Cells[9,8].ClearContents();
			sheet.Cells[10,8].ClearContents();
			sheet.Cells[11,8].ClearContents();
			sheet.Cells[12,8].ClearContents();
			sheet.Cells[14,8].ClearContents();
			sheet.Cells[18,8].ClearContents();
			sheet.Cells[19,8].ClearContents();
			sheet.Cells[20,8].ClearContents();
			sheet.Cells[21,8].ClearContents();
			sheet.Cells[24,8].ClearContents();
			sheet.Cells[28,8].ClearContents();
			sheet.Cells[29,8].ClearContents();
			sheet.Cells[30,8].ClearContents();
			sheet.Cells[33,8].ClearContents();
			sheet.Cells[34,8].ClearContents();
			sheet.Cells[35,8].ClearContents();
		
		}

		
		//get each agencydata
		private string GetData(string locationId, int cyMonth) {

			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc1.* from (select z1.formcellid, z1.cellvalue,z2.agencyid,z2.regionid,z2.name, z2.STATE, z2.shortname from 
				tsubmissiondata203 z1, (select a1.submissionid, a2.agencyid,a2.regionid, a2.name, a2.STATE, a2.revision, a2.shortname
				from tsubmission203 a1, (SELECT w.AGENCYID,w.REGIONID, w.NAME, w.STATE, MAX(w.REVISION) REVISION, w.shortname FROM 
				(select t1.revision,t1.statusid, t2.* from tsubmission203 t1,(SELECT R.REGIONID,ta.Name , st.Name STATE, TA.AgencyId, st.shortname
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '203' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				$AGENCYID$ ) t2 where t1.agencyid = t2.agencyid and
				t1.forcymonth = $CM$ and t1.statusid ='p' ) w gROUP BY 
				w.AGENCYID, w.REGIONID, w.NAME, w.STATE, w.shortname) a2
				where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
				a1.forcymonth = $CM$ and a1.statusid ='p' ) z2
				where z1.submissionid = z2.submissionid) fc1,TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				order by fc1.regionid, fc1.agencyid
					"); 
		
				sql.Replace("$CM$", cyMonth.ToString());
			
				if(Convert.ToInt32(locationId)==0)	//US 
					sql.Replace("$AGENCYID$","");	
				else if(Convert.ToInt32(locationId)<0)	//Region
					sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
				else
					sql.Replace("$AGENCYID$", "WHERE TA.AGENCYID =" + locationId); 
			
			return sql.ToString();
		}

        //get each agencydata
        private string GetDatafor94(string locationId, int cyMonth)
        {

            StringBuilder sql = new StringBuilder(@" SELECT elementid,agencyid, cellvalue,cymonth
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20036,20037,20038,20040,20041,20042,20043,20049,20050,20051,20052,20016,20017,20013,20014,20015) 
			$AGENCYID$
            UNION 
			SELECT 2004748 AS elementid, agencyid,  SUM(cellvalue) AS cellvalue,cymonth 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20047,20048)  $AGENCYID$
			GROUP BY  agencyid, cyMonth
            union
            SELECT 2004251 AS elementid, agencyid,  SUM(cellvalue) AS cellvalue,cymonth 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20042,20051)  $AGENCYID$
			GROUP BY  agencyid, cyMonth
			UNION 
			SELECT 2001617 AS elementid, A.agencyid, 
			CASE 
			WHEN B.cellvalue=null
			THEN 0
			ELSE 
			 B.cellvalue/A.cellvalue*100
			 END AS cellvalue ,A.cymonth
			FROM 
			(SELECT  elementid, agencyid, cymonth, cellvalue AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid=20016  $AGENCYID$
			) AS A
			INNER JOIN 
			(SELECT  elementid, agencyid, cymonth, cellvalue AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid=20017 $AGENCYID$
			) AS B
			ON A.agencyid=B.agencyid AND A.cymonth=B.cymonth
		 ");

            sql.Replace("$CM$", cyMonth.ToString());

            if (Convert.ToInt32(locationId) == 0)	//US 
                sql.Replace("$AGENCYID$", "");
            else if (Convert.ToInt32(locationId) < 0)	//Region
                sql.Replace("$AGENCYID$", "  and REGIONID =" + locationId);
            else
                sql.Replace("$AGENCYID$", " and AGENCYID =" + locationId);

            return sql.ToString();
        } 
		//get agency list
		private string GetN(string locationId, int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
				SELECT R.REGIONID,ta.Name , st.Name STATE, TA.AgencyId, st.shortname,st.stateid
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '203' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
						$AGENCYID$
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			return sql.ToString();
		}

        

		private string GetTotalData(string locationId, int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc1.* from (select formcellid, sum(cellvalue) sumcellvalue from(
				select z1.formcellid, z1.cellvalue from tsubmissiondata203 z1, 
				(select a1.submissionid, a2.agencyid,a2.revision from tsubmission203 a1, (SELECT w.AGENCYID, MAX(w.REVISION) REVISION FROM 
				(select t1.revision, t2.* from tsubmission203 t1,(SELECT TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
					WHERE FormId = '203' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd 
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
					INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
					$AGENCYID$ ) t2 where t1.agencyid = t2.agencyid and
					t1.forcymonth = $CM$ and t1.statusid ='p' ) w gROUP BY 
					w.AGENCYID) a2 where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
					a1.forcymonth = $CM$ and a1.statusid ='p' ) z2
					where z1.submissionid = z2.submissionid ) N group by formcellid ) fc1,
					TFormcell fc2 where fc1.formcellid = fc2.formcellid ORDER BY ROWNUMBER
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
						
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			
			return sql.ToString();
		}

        private string GetTotalDatafor94(string locationId, int cyMonth)
        {

            StringBuilder sql = new StringBuilder(@" 
			SELECT elementid, cymonth,SUM(cellvalue)
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20036,20037,20038,20040,20041,20042,20043,20049,20050,20051,20052,20016,20017,20013,20014,20015) 
			$AGENCYID$
		     GROUP BY elementid,cymonth
          UNION 
			SELECT 2004748 AS elementid,  cymonth, SUM(cellvalue) AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20047,20048) $AGENCYID$
			GROUP BY cymonth
           UNION 
			SELECT 2004251 AS elementid,  cymonth, SUM(cellvalue) AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid IN (20042,20051) $AGENCYID$
			GROUP BY cymonth
			UNION 
			SELECT 2001617 AS elementid, A.cymonth, 
			CASE 
			WHEN B.cellvalue=null
			THEN 0
			ELSE 
			 B.cellvalue/A.cellvalue*100
			 END AS cellvalue 
			FROM 
			(SELECT  elementid, cymonth, SUM(cellvalue) AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid=20016  $AGENCYID$
			GROUP BY ElementId,CYMonth
			) AS A
			INNER JOIN 
			(SELECT  elementid,  cymonth, SUM(cellvalue) AS cellvalue 
			FROM s1..TMeasure020
			WHERE CYMonth=$CM$ AND elementid=20017 $AGENCYID$
			GROUP BY elementid, CYMonth
			) AS B
			ON  A.cymonth=B.cymonth
          ");

            sql.Replace("$CM$", cyMonth.ToString());

            if (Convert.ToInt32(locationId) == 0)	//US 
                sql.Replace("$AGENCYID$", "");
            else if (Convert.ToInt32(locationId) < 0)	//Region
                sql.Replace("$AGENCYID$", "  and REGIONID =" + locationId);
            else
                sql.Replace("$AGENCYID$", "  and STATEID =" + locationId);

            return sql.ToString();
        } 
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = (string)timeIn[0];	//fisical year
			cyMonth = Convert.ToInt32(cy + "09");	//forcymonth
		}


		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}

	}
}
