/*
 * SNAF013-R4
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNFA013R4.cs 2     6/06/13 3:09p Jshi $
 * WIC FED/STATE/LOCAL NSA OUTLAYS 
 * 
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Collections;

namespace Ndb8.Business {

	public class NdbSNFA013R4: NdbReport {
		protected int cy;	//store selected year
		protected int cyMonth;	//store selected year month
		protected string locationId;	//the selected location
		protected int sheetNumber;
		protected int i;	//the index for output row
		protected int regionid;	//region id or the selected state related region id 
		string con = NdbConfiguration.ConnectionString;
        string reportDate, reportTime;
		protected bool bo = false;	//for select US total
		protected bool la = false;	//for region -2
        protected bool lb = false;	//for region -4
		
		protected string lagencyId;	//store previou agencyid
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};
		
		public NdbSNFA013R4() {
			sheetNumber = 0;
			
		}


		public override SAExcelApplication GenerateWorkBook() {
			
			xlApp = new SAExcelApplication();
			
			locationId = LocationIn.Replace(",",""); 
			long type = Convert.ToInt64(locationId);
			
			if(type == 0)	//for US total
			{	
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA013R4U.xlsx",false);
				bo =true;
			}
			else 			
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA013R4.xlsx",false);
            reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");	
			PutData(xlApp,locationId, cyMonth);
			return xlApp;
		}


		private void PutData(SAExcelApplication xl, string locationId, int cyMonth) 
		{ 
			DataSet ds = SqlAccess.ExecuteDataset(con,	CommandType.Text, GetData(locationId,cyMonth));	//get each agency data
			DataTable table1 = ds.Tables[0];
			DataSet dsr;	//region total data
			DataTable table2;
			DataSet dsu;	//national total data
			DataTable table3;
			SAWorksheet sheet;
			string rowa, rowb;
			string aa = "1";
			string bb = "2";
			string cc = "3";
			string dd = "4";
			string ee = "5";
			string ff = "6";
			string gg = "7";
			string hh = "8";
			string ii = "9";
			double [] A = new double[120];	//store 798A 5a01
			double [] B = new double[120];	//store 798A 5a02
			double [] C = new double[120];	//store 798A 5a03
			double [] D = new double[120];	//store 798A 5a04
			double [] E = new double[120];	//store 798A 5a05
			double [] F = new double[120];	//store 798A 5a06
			double [] G = new double[120];	//store 798A 5a07
			double [] H = new double[120];	//store 798A 5a08
			double [] I = new double[120];	//store 798A 5a09
			double [] A1 = new double[120];	//store 798A 5b01
			double [] B1 = new double[120];	//store 798A 5b02
			double [] C1 = new double[120];	//store 798A 5b03
			double [] D1 = new double[120];	//store 798A 5b04
			double [] E1 = new double[120];	//store 798A 5b05
			double [] F1 = new double[120];	//store 798A 5b06
			double [] G1 = new double[120];	//store 798A 5b07
			double [] H1 = new double[120];	//store 798A 5b08
			double [] I1 = new double[120];	//store 798A 5b09
			
			
			if( cyMonth > 200209&& cyMonth <= 200909)	//different version
			{
				rowa = "45";
				rowb = "46";
			}
			else
			{
				rowa = "44";
				rowb = "45";
			}
						
			string agencyId;

			sheet = createOneSheet();
			
			int nRowCount = table1.Rows.Count;
			if (nRowCount==0)
			{
				sheet.Cells[8,1].Value = "No data found for the selected criteria";

				return;
			}
			
			//Sheet 1
			int lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));	//first regionid
						
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));	
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if ((!lagencyId.Equals(agencyId))||(index == (nRowCount-1)))	//Regional total
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
						dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(),cyMonth)); 
						lregionid = regionid;
						table2 = dsr.Tables[0];
						int nRowCount2 = table2.Rows.Count; 
						for(int index2 = 0; 	index2 < nRowCount2; index2 ++)
						{
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(aa))
							{
								sheet.Cells[7 + i,2].Value = table2.Rows[index2].ItemArray.GetValue(3);
								A[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ee))
							{
								sheet.Cells[7 + i,3].Value = table2.Rows[index2].ItemArray.GetValue(3);
								E[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(bb))
							{
								sheet.Cells[7 + i,5].Value = table2.Rows[index2].ItemArray.GetValue(3);
								B[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ff))
							{
								sheet.Cells[7 + i,6].Value = table2.Rows[index2].ItemArray.GetValue(3);
								F[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(cc))
							{
								sheet.Cells[7 + i,8].Value = table2.Rows[index2].ItemArray.GetValue(3);
								C[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(gg))
							{
								sheet.Cells[7 + i,9].Value = table2.Rows[index2].ItemArray.GetValue(3);
								G[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
							}
							if(!(A[i].Equals(0.0)&&E[i].Equals(0.0)))	//sum for total
								sheet.Cells[7 + i,4].Value = A[i]+E[i];
							if(!(B[i].Equals(0.0)&&F[i].Equals(0.0)))
								sheet.Cells[7 + i,7].Value = B[i]+F[i];
							if(!(C[i].Equals(0.0)&&G[i].Equals(0.0)))
								sheet.Cells[7 + i,10].Value = C[i]+G[i];
						}
						
						Outlay();

					}

					if(index != (nRowCount-1))	//agency name
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll > 21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}
					
				}
				//Agency data
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(aa))
				{
					sheet.Cells[7 + i,2].Value = table1.Rows[index].ItemArray.GetValue(3);
					A[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ee))
				{
					sheet.Cells[7 + i,3].Value = table1.Rows[index].ItemArray.GetValue(3);
					E[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(bb))
				{
					sheet.Cells[7 + i,5].Value = table1.Rows[index].ItemArray.GetValue(3);
					B[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ff))
				{
					sheet.Cells[7 + i,6].Value = table1.Rows[index].ItemArray.GetValue(3);
					F[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(cc))
				{
					sheet.Cells[7 + i,8].Value = table1.Rows[index].ItemArray.GetValue(3);
					C[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(gg))
				{
					sheet.Cells[7 + i,9].Value = table1.Rows[index].ItemArray.GetValue(3);
					G[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
				}
				if(!(A[i].Equals(0.0)&&E[i].Equals(0.0)))	//sum for total
					sheet.Cells[7 + i,4].Value = A[i]+E[i];
				if(!(B[i].Equals(0.0)&&F[i].Equals(0.0)))
					sheet.Cells[7 + i,7].Value = B[i]+F[i];
				if(!(C[i].Equals(0.0)&&G[i].Equals(0.0)))
					sheet.Cells[7 + i,10].Value = C[i]+G[i];
			} 
			
			//National total
			dsu = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData("0",cyMonth)); 
			table3 = dsu.Tables[0];
			int nRowCount3 = table3.Rows.Count; 
			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 11; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			//National total
			for(int index2 = 0; 	index2 < nRowCount3; index2 ++)
			{
							
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(aa))
				{
					sheet.Cells[7 + i,2].Value = table3.Rows[index2].ItemArray.GetValue(3);
					A[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ee))
				{
					sheet.Cells[7 + i,3].Value = table3.Rows[index2].ItemArray.GetValue(3);
					E[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(bb))
				{
								
					sheet.Cells[7 + i,5].Value = table3.Rows[index2].ItemArray.GetValue(3);
					B[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ff))
				{
					sheet.Cells[7 + i,6].Value = table3.Rows[index2].ItemArray.GetValue(3);
					F[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(cc))
				{
								
					sheet.Cells[7 + i,8].Value = table3.Rows[index2].ItemArray.GetValue(3);
					C[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(gg))
				{
					sheet.Cells[7 + i,9].Value = table3.Rows[index2].ItemArray.GetValue(3);
					G[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
				}
				if(!(A[i].Equals(0.0)&&E[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = A[i]+E[i];
				if(!(B[i].Equals(0.0)&&F[i].Equals(0.0)))
					sheet.Cells[7 + i,7].Value = B[i]+F[i];
				if(!(C[i].Equals(0.0)&&G[i].Equals(0.0)))
					sheet.Cells[7 + i,10].Value = C[i]+G[i];
			}


			
			//Sheet 2
			lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));
			sheet = createOneSheet();
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if (!lagencyId.Equals(agencyId)||(index == (nRowCount-1)))
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
						dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(),cyMonth)); 
						lregionid = regionid;
						table2 = dsr.Tables[0];
						int nRowCount2 = table2.Rows.Count; 
						for(int index2 = 0; 	index2 < nRowCount2; index2 ++)
						{
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(dd))
							{
								sheet.Cells[7 + i,2].Value = table2.Rows[index2].ItemArray.GetValue(3);
								D[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(hh))
							{
								sheet.Cells[7 + i,3].Value = table2.Rows[index2].ItemArray.GetValue(3);
								H[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ii))
							{
								sheet.Cells[7 + i,7].Value = table2.Rows[index2].ItemArray.GetValue(3);
								I[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
					
							}
				
							if(!(D[i].Equals(0.0)&&H[i].Equals(0.0)))
								sheet.Cells[7 + i,4].Value = D[i]+H[i];
							if(!(A[i].Equals(0.0)&&B[i].Equals(0.0)&&C[i].Equals(0.0)&&D[i].Equals(0.0)))
								sheet.Cells[7 + i,5].Value = A[i]+B[i]+C[i]+D[i];
							if(!(E[i].Equals(0.0)&&F[i].Equals(0.0)&&G[i].Equals(0.0)&&H[i].Equals(0.0)))
								sheet.Cells[7 + i,6].Value = E[i]+F[i]+G[i]+H[i];
						}
						
						Outlay();
						}

										
					if(index != (nRowCount-1))
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll >21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}
					
				}
				
				if(index == (nRowCount-1))	//for last agency
				{
					i--;
					i--;
					i--;
				}
				
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(dd))
				{
					sheet.Cells[7 + i,2].Value = table1.Rows[index].ItemArray.GetValue(3);
					D[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(hh))
				{
					sheet.Cells[7 + i,3].Value = table1.Rows[index].ItemArray.GetValue(3);
					H[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowa)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ii))
				{
					sheet.Cells[7 + i,7].Value = table1.Rows[index].ItemArray.GetValue(3);
					I[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
					
				}
				
				if(!(D[i].Equals(0.0)&&H[i].Equals(0.0)))
						sheet.Cells[7 + i,4].Value = D[i]+H[i];
				if(!(A[i].Equals(0.0)&&B[i].Equals(0.0)&&C[i].Equals(0.0)&&D[i].Equals(0.0)))
						sheet.Cells[7 + i,5].Value = A[i]+B[i]+C[i]+D[i];
				if(!(E[i].Equals(0.0)&&F[i].Equals(0.0)&&G[i].Equals(0.0)&&H[i].Equals(0.0)))
					sheet.Cells[7 + i,6].Value = E[i]+F[i]+G[i]+H[i];
			}
			
			i++;
			i++;
			i++;
		
			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 8; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			
			for(int index2 = 0; 	index2 < nRowCount3; index2 ++)
			{
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(dd))
				{
					sheet.Cells[7 + i,2].Value = table3.Rows[index2].ItemArray.GetValue(3);
					D[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(hh))
				{
					sheet.Cells[7 + i,3].Value = table3.Rows[index2].ItemArray.GetValue(3);
					H[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowa)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ii))
				{
					sheet.Cells[7 + i,7].Value = table3.Rows[index2].ItemArray.GetValue(3);
					I[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
					
				}
				
				if(!(D[i].Equals(0.0)&&H[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = D[i]+H[i];
				if(!(A[i].Equals(0.0)&&B[i].Equals(0.0)&&C[i].Equals(0.0)&&D[i].Equals(0.0)))
					sheet.Cells[7 + i,5].Value = A[i]+B[i]+C[i]+D[i];
				if(!(E[i].Equals(0.0)&&F[i].Equals(0.0)&&G[i].Equals(0.0)&&H[i].Equals(0.0)))
					sheet.Cells[7 + i,6].Value = E[i]+F[i]+G[i]+H[i];
			}

			
			//Sheet 3
			lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));

			sheet = createOneSheet();
			
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if (!lagencyId.Equals(agencyId)||(index == (nRowCount-1)))
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
						dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(),cyMonth)); 
						lregionid = regionid;
						table2 = dsr.Tables[0];
						int nRowCount2 = table2.Rows.Count; 
						for(int index2 = 0; 	index2 < nRowCount2; index2 ++)
						{
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(aa))
							{
								sheet.Cells[7 + i,2].Value = table2.Rows[index2].ItemArray.GetValue(3);
								A1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ee))
							{
								sheet.Cells[7 + i,3].Value = table2.Rows[index2].ItemArray.GetValue(3);
								E1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(bb))
							{
								sheet.Cells[7 + i,5].Value = table2.Rows[index2].ItemArray.GetValue(3);
								B1[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ff))
							{
								sheet.Cells[7 + i,6].Value = table2.Rows[index2].ItemArray.GetValue(3);
								F1[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(cc))
							{
								sheet.Cells[7 + i,8].Value = table2.Rows[index2].ItemArray.GetValue(3);
								C1[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(gg))
							{
								sheet.Cells[7 + i,9].Value = table2.Rows[index2].ItemArray.GetValue(3);
								G1[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
							}
							if(!(A1[i].Equals(0.0)&&E1[i].Equals(0.0)))
								sheet.Cells[7 + i,4].Value = A1[i]+E1[i];
							if(!(B1[i].Equals(0.0)&&F1[i].Equals(0.0)))
								sheet.Cells[7 + i,7].Value = B1[i]+F1[i];
							if(!(C1[i].Equals(0.0)&&G1[i].Equals(0.0)))
								sheet.Cells[7 + i,10].Value = C1[i]+G1[i];
						} 
						
						Outlay();
					}
					
					if(index != (nRowCount-1))
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll >21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}
					
				}
				
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(aa))
				{
					sheet.Cells[7 + i,2].Value = table1.Rows[index].ItemArray.GetValue(3);
					A1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ee))
				{
					sheet.Cells[7 + i,3].Value = table1.Rows[index].ItemArray.GetValue(3);
					E1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(bb))
				{
					sheet.Cells[7 + i,5].Value = table1.Rows[index].ItemArray.GetValue(3);
					B1[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ff))
				{
					sheet.Cells[7 + i,6].Value = table1.Rows[index].ItemArray.GetValue(3);
					F1[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(cc))
				{
					sheet.Cells[7 + i,8].Value = table1.Rows[index].ItemArray.GetValue(3);
					C1[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(gg))
				{
					sheet.Cells[7 + i,9].Value = table1.Rows[index].ItemArray.GetValue(3);
					G1[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
				}
				if(!(A1[i].Equals(0.0)&&E1[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = A1[i]+E1[i];
				if(!(B1[i].Equals(0.0)&&F1[i].Equals(0.0)))
					sheet.Cells[7 + i,7].Value = B1[i]+F1[i];
				if(!(C1[i].Equals(0.0)&&G1[i].Equals(0.0)))
					sheet.Cells[7 + i,10].Value = C1[i]+G1[i];
			} 

			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 11; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			
			for(int index2 = 0; 	index2 < nRowCount3; index2 ++)
			{
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(aa))
				{
					sheet.Cells[7 + i,2].Value = table3.Rows[index2].ItemArray.GetValue(3);
					A1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ee))
				{
					sheet.Cells[7 + i,3].Value = table3.Rows[index2].ItemArray.GetValue(3);
					E1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(bb))
				{
					sheet.Cells[7 + i,5].Value = table3.Rows[index2].ItemArray.GetValue(3);
					B1[i] = (Convert.ToDouble(sheet.Cells[7 + i,5].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ff))
				{
					sheet.Cells[7 + i,6].Value = table3.Rows[index2].ItemArray.GetValue(3);
					F1[i] = (Convert.ToDouble(sheet.Cells[7 + i,6].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(cc))
				{
					sheet.Cells[7 + i,8].Value = table3.Rows[index2].ItemArray.GetValue(3);
					C1[i] = (Convert.ToDouble(sheet.Cells[7 + i,8].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(gg))
				{
					sheet.Cells[7 + i,9].Value = table3.Rows[index2].ItemArray.GetValue(3);
					G1[i] = (Convert.ToDouble(sheet.Cells[7 + i,9].Value));
				}
				if(!(A1[i].Equals(0.0)&&E1[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = A1[i]+E1[i];
				if(!(B1[i].Equals(0.0)&&F1[i].Equals(0.0)))
					sheet.Cells[7 + i,7].Value = B1[i]+F1[i];
				if(!(C1[i].Equals(0.0)&&G1[i].Equals(0.0)))
					sheet.Cells[7 + i,10].Value = C1[i]+G1[i];
			} 


			//Sheet 4
			lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));
			
			sheet = createOneSheet();
			
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if (!lagencyId.Equals(agencyId)||(index == (nRowCount-1)))
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
						dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(),cyMonth)); 
						lregionid = regionid;
						table2 = dsr.Tables[0];
						int nRowCount2 = table2.Rows.Count; 
						for(int index2 = 0; 	index2 < nRowCount2; index2 ++)
						{
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(dd))
							{
								sheet.Cells[7 + i,2].Value = table2.Rows[index2].ItemArray.GetValue(3);
								D1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(hh))
							{
								sheet.Cells[7 + i,3].Value = table2.Rows[index2].ItemArray.GetValue(3);
								H1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
							}
							if (table2.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
								&&table2.Rows[index2].ItemArray.GetValue(1).Equals(ii))
							{
								sheet.Cells[7 + i,7].Value = table2.Rows[index2].ItemArray.GetValue(3);
								I1[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
					
							}
				
							if(!(D1[i].Equals(0.0)&&H1[i].Equals(0.0)))
								sheet.Cells[7 + i,4].Value = D1[i]+H1[i];
							if(!(A1[i].Equals(0.0)&&B1[i].Equals(0.0)&&C1[i].Equals(0.0)&&D1[i].Equals(0.0)))
								sheet.Cells[7 + i,5].Value = A1[i]+B1[i]+C1[i]+D1[i];
							if(!(E1[i].Equals(0.0)&&F1[i].Equals(0.0)&&G1[i].Equals(0.0)&&H1[i].Equals(0.0)))
								sheet.Cells[7 + i,6].Value = E1[i]+F1[i]+G1[i]+H1[i];
						}
						
						Outlay();
					}
					
					if(index != (nRowCount-1))
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll >21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}
					
				}
				
				if(index == (nRowCount-1))
				{
					i--;
					i--;
					i--;
				}
				
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(dd))
				{
					sheet.Cells[7 + i,2].Value = table1.Rows[index].ItemArray.GetValue(3);
					D1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(hh))
				{
					sheet.Cells[7 + i,3].Value = table1.Rows[index].ItemArray.GetValue(3);
					H1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table1.Rows[index].ItemArray.GetValue(0).Equals(rowb)
					&&table1.Rows[index].ItemArray.GetValue(1).Equals(ii))
				{
					sheet.Cells[7 + i,7].Value = table1.Rows[index].ItemArray.GetValue(3);
					I1[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
					
				}
				
				
				if(!(D1[i].Equals(0.0)&&H1[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = D1[i]+H1[i];
				if(!(A1[i].Equals(0.0)&&B1[i].Equals(0.0)&&C1[i].Equals(0.0)&&D1[i].Equals(0.0)))
					sheet.Cells[7 + i,5].Value = A1[i]+B1[i]+C1[i]+D1[i];
				if(!(E1[i].Equals(0.0)&&F1[i].Equals(0.0)&&G1[i].Equals(0.0)&&H1[i].Equals(0.0)))
					sheet.Cells[7 + i,6].Value = E1[i]+F1[i]+G1[i]+H1[i];
			}

			i++;
			i++;
			i++;
			
			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 8; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			
			for(int index2 = 0; 	index2 < nRowCount3; index2 ++)
			{
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(dd))
				{
					sheet.Cells[7 + i,2].Value = table3.Rows[index2].ItemArray.GetValue(3);
					D1[i] = (Convert.ToDouble(sheet.Cells[7 + i,2].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(hh))
				{
					sheet.Cells[7 + i,3].Value = table3.Rows[index2].ItemArray.GetValue(3);
					H1[i] = (Convert.ToDouble(sheet.Cells[7 + i,3].Value));
				}
				if (table3.Rows[index2].ItemArray.GetValue(0).Equals(rowb)
					&&table3.Rows[index2].ItemArray.GetValue(1).Equals(ii))
				{
					sheet.Cells[7 + i,7].Value = table3.Rows[index2].ItemArray.GetValue(3);
					I1[i] = (Convert.ToDouble(sheet.Cells[7 + i,7].Value));
				}
				
				if(!(D1[i].Equals(0.0)&&H1[i].Equals(0.0)))
					sheet.Cells[7 + i,4].Value = D1[i]+H1[i];
				if(!(A1[i].Equals(0.0)&&B1[i].Equals(0.0)&&C1[i].Equals(0.0)&&D1[i].Equals(0.0)))
					sheet.Cells[7 + i,5].Value = A1[i]+B1[i]+C1[i]+D1[i];
				if(!(E1[i].Equals(0.0)&&F1[i].Equals(0.0)&&G1[i].Equals(0.0)&&H1[i].Equals(0.0)))
					sheet.Cells[7 + i,6].Value = E1[i]+F1[i]+G1[i]+H1[i];
			}

			
			//Sheet 5
			lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));
			
			sheet = createOneSheet();
			
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if (!lagencyId.Equals(agencyId)||(index == (nRowCount-1)))
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
						
						lregionid = regionid;
						if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)))
							sheet.Cells[7 + i,2].Value = A[i]+A1[i];
						if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)))
							sheet.Cells[7 + i,3].Value = E[i]+E1[i];
						if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&E[i].Equals(0.0)&&E1[i].Equals(0.0)))
							sheet.Cells[7 + i,4].Value = A[i]+A1[i]+E[i]+E1[i];
						if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)))
							sheet.Cells[7 + i,5].Value = B[i]+B1[i];
						if(!(F[i].Equals(0.0)&&F1[i].Equals(0.0)))
							sheet.Cells[7 + i,6].Value = F[i]+F1[i];
						if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)))
							sheet.Cells[7 + i,7].Value = B[i]+B1[i]+F[i]+F1[i];
						if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)))
							sheet.Cells[7 + i,8].Value = C[i]+C1[i];
						if(!(G[i].Equals(0.0)&&G1[i].Equals(0.0)))
							sheet.Cells[7 + i,9].Value = G[i]+G1[i];
						if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)&&G[i].Equals(0.0)&&G1[i].Equals(0.0)))
							sheet.Cells[7 + i,10].Value = C[i]+C1[i]+G[i]+G1[i];
						Outlay();
					}

					if(index != (nRowCount-1))	//agency name
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll > 21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}

					if(index != (nRowCount-1))
						sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					
					if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)))
						sheet.Cells[7 + i,2].Value = A[i]+A1[i];
					if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)))
						sheet.Cells[7 + i,3].Value = E[i]+E1[i];
					if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&E[i].Equals(0.0)&&E1[i].Equals(0.0)))
						sheet.Cells[7 + i,4].Value = A[i]+A1[i]+E[i]+E1[i];
					if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)))
						sheet.Cells[7 + i,5].Value = B[i]+B1[i];
					if(!(F[i].Equals(0.0)&&F1[i].Equals(0.0)))
						sheet.Cells[7 + i,6].Value = F[i]+F1[i];
					if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)))
						sheet.Cells[7 + i,7].Value = B[i]+B1[i]+F[i]+F1[i];
					if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)))
						sheet.Cells[7 + i,8].Value = C[i]+C1[i];
					if(!(G[i].Equals(0.0)&&G1[i].Equals(0.0)))
						sheet.Cells[7 + i,9].Value = G[i]+G1[i];
					if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)&&G[i].Equals(0.0)&&G1[i].Equals(0.0)))
						sheet.Cells[7 + i,10].Value = C[i]+C1[i]+G[i]+G1[i];
				}
			}

			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 11; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			
			if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)))
				sheet.Cells[7 + i,2].Value = A[i]+A1[i];
			if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)))
				sheet.Cells[7 + i,3].Value = E[i]+E1[i];
			if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&E[i].Equals(0.0)&&E1[i].Equals(0.0)))
				sheet.Cells[7 + i,4].Value = A[i]+A1[i]+E[i]+E1[i];
			if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)))
				sheet.Cells[7 + i,5].Value = B[i]+B1[i];
			if(!(F[i].Equals(0.0)&&F1[i].Equals(0.0)))
				sheet.Cells[7 + i,6].Value = F[i]+F1[i];
			if(!(B[i].Equals(0.0)&&B1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)))
				sheet.Cells[7 + i,7].Value = B[i]+B1[i]+F[i]+F1[i];
			if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)))
				sheet.Cells[7 + i,8].Value = C[i]+C1[i];
			if(!(G[i].Equals(0.0)&&G1[i].Equals(0.0)))
				sheet.Cells[7 + i,9].Value = G[i]+G1[i];
			if(!(C[i].Equals(0.0)&&C1[i].Equals(0.0)&&G[i].Equals(0.0)&&G1[i].Equals(0.0)))
				sheet.Cells[7 + i,10].Value = C[i]+C1[i]+G[i]+G1[i];
			
			
			//Sheet 6
			lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(5));
			
			sheet = createOneSheet();
			
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5));
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(4);
				if (!lagencyId.Equals(agencyId)||(index == (nRowCount-1)))
				{
					lagencyId = agencyId;
					i++;
                    for (int j = 2; j < 8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
					if((lregionid!=regionid)||(index == (nRowCount-1)))
					{
						sheet.Cells[7 + i, 1].Value =regionName[8+Convert.ToInt32(table1.Rows[index-1].ItemArray.GetValue(5))];
									
						lregionid = regionid;
						
						if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)))
							sheet.Cells[7 + i,2].Value = D[i]+D1[i];
						if(!(H[i].Equals(0.0)&&H1[i].Equals(0.0)))
							sheet.Cells[7 + i,3].Value = H[i]+H1[i];
						if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
							sheet.Cells[7 + i,4].Value = D[i]+D1[i]+H[i]+H1[i];
						if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&B[i].Equals(0.0)&&B1[i].Equals(0.0)
							&&C[i].Equals(0.0)&&C1[i].Equals(0.0)&&D[i].Equals(0.0)&&D1[i].Equals(0.0)))
							sheet.Cells[7 + i,5].Value = A[i]+A1[i]+B[i]+B1[i]+C[i]+C1[i]+D[i]+D1[i];
						if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)
							&&G[i].Equals(0.0)&&G1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
							sheet.Cells[7 + i,6].Value = E[i]+E1[i]+F[i]+F1[i]+G[i]+G1[i]+H[i]+H1[i];
						if(!(I[i].Equals(0.0)&&I1[i].Equals(0.0)))
							sheet.Cells[7 + i,7].Value = I[i]+I1[i];
						
						Outlay();
					}
					
					if(index != (nRowCount-1))
					{
						int ll = ((string) table1.Rows[index].ItemArray.GetValue(7)).Length;
						if (ll >21 )
							sheet.Cells[7 + i,1].Value = ((string) table1.Rows[index].ItemArray.GetValue(7)).Substring(0,21);
						else 
							sheet.Cells[7 + i,1].Value = (string) table1.Rows[index].ItemArray.GetValue(7); 
					}
					
					if(index == (nRowCount-1))
					{
						i--;
						i--;
						i--;
					}
					
					if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)))
						sheet.Cells[7 + i,2].Value = D[i]+D1[i];
					if(!(H[i].Equals(0.0)&&H1[i].Equals(0.0)))
						sheet.Cells[7 + i,3].Value = H[i]+H1[i];
					if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
						sheet.Cells[7 + i,4].Value = D[i]+D1[i]+H[i]+H1[i];
					if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&B[i].Equals(0.0)&&B1[i].Equals(0.0)
						&&C[i].Equals(0.0)&&C1[i].Equals(0.0)&&D[i].Equals(0.0)&&D1[i].Equals(0.0)))
						sheet.Cells[7 + i,5].Value = A[i]+A1[i]+B[i]+B1[i]+C[i]+C1[i]+D[i]+D1[i];
					if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)
						&&G[i].Equals(0.0)&&G1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
						sheet.Cells[7 + i,6].Value = E[i]+E1[i]+F[i]+F1[i]+G[i]+G1[i]+H[i]+H1[i];
					if(!(I[i].Equals(0.0)&&I1[i].Equals(0.0)))
						sheet.Cells[7 + i,7].Value = I[i]+I1[i];
				}
			}
			
			i++;
			i++;
			i++;
			
			sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
			if(!bo)
			for (int j = 7; j < (8+i); j++)	// draw border
				for (int k = 1; k < 8; k++)
				{
					sheet.Cells[j,k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[j,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			
			if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)))
				sheet.Cells[7 + i,2].Value = D[i]+D1[i];
			if(!(H[i].Equals(0.0)&&H1[i].Equals(0.0)))
				sheet.Cells[7 + i,3].Value = H[i]+H1[i];
			if(!(D[i].Equals(0.0)&&D1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
				sheet.Cells[7 + i,4].Value = D[i]+D1[i]+H[i]+H1[i];
			if(!(A[i].Equals(0.0)&&A1[i].Equals(0.0)&&B[i].Equals(0.0)&&B1[i].Equals(0.0)
				&&C[i].Equals(0.0)&&C1[i].Equals(0.0)&&D[i].Equals(0.0)&&D1[i].Equals(0.0)))
				sheet.Cells[7 + i,5].Value = A[i]+A1[i]+B[i]+B1[i]+C[i]+C1[i]+D[i]+D1[i];
			if(!(E[i].Equals(0.0)&&E1[i].Equals(0.0)&&F[i].Equals(0.0)&&F1[i].Equals(0.0)
				&&G[i].Equals(0.0)&&G1[i].Equals(0.0)&&H[i].Equals(0.0)&&H1[i].Equals(0.0)))
				sheet.Cells[7 + i,6].Value = E[i]+E1[i]+F[i]+F1[i]+G[i]+G1[i]+H[i]+H1[i];
			if(!(I[i].Equals(0.0)&&I1[i].Equals(0.0)))
				sheet.Cells[7 + i,7].Value = I[i]+I1[i];

		} 

		
        //create sheet
		private SAWorksheet createOneSheet() 
		{
			i =0;	//reset row index
			la =true;
			lb =true;
			lagencyId = "";
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;
			sheet.Cells[3,2].Value = "FOR FISCAL YEAR " + cy;
			if(bo)
			{
				sheet.Cells[53,2].Value = "FOR FISCAL YEAR " + cy;
				sheet.Cells[104,2].Value = "FOR FISCAL YEAR " + cy;
                sheet.Cells[51, 10].Value = reportDate;
                sheet.Cells[52, 10].Value = reportTime;
                sheet.Cells[102, 10].Value = reportDate;
                sheet.Cells[103, 10].Value = reportTime;
			}
            sheet.Cells[1, 10].Value = reportDate;
            sheet.Cells[2, 10].Value = reportTime;
			return sheet; 
		}
	
		
		//get all data
		private string GetData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc2.columnnumber, fc1.*
					from (
					select z1.formcellid, z1.cellvalue,z2.agencyid, z2.regionid,z2.name, z2.shortname from 
					tsubmissiondata798 z1, 
					(select a1.submissionid, a2.agencyid,a2.regionid, a2.name, a2.shortname, a2.revision
					from tsubmission798 a1, (SELECT w.AGENCYID, w.REGIONID, w.NAME, w.SHORTNAME, MAX(w.REVISION) REVISION FROM 
					(select t1.revision, t2.* from tsubmission798 t1,(SELECT R.REGIONID,R.Name, TA.SHORTName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
						$AGENCYID$
					) t2 where t1.agencyid = t2.agencyid and
					t1.forcymonth =$CM$ and t1.statusid ='p' and t1.submissiontypeID ='CLOSE') w gROUP BY 
					w.AGENCYID, w.REGIONID, w.NAME, w.shortNAME) a2
					where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
					a1.forcymonth =$CM$ and a1.statusid ='p' and a1.submissiontypeID ='CLOSE') z2
					where z1.submissionid = z2.submissionid) fc1,
					TFormcell fc2 where fc1.formcellid = fc2.formcellid 
					and fc2.rownumber between $ROW$ order by fc1.regionid,fc1.agencyid
					"); 
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(Convert.ToInt32(locationId)==0)	//US 
				sql.Replace("$AGENCYID$","");	
			else if(Convert.ToInt32(locationId)<0)	//Region
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			else
				sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			
			if(cyMonth > 200209&& cyMonth <=200909)
				sql.Replace("$ROW$", "'45' AND '46'");
			else
				sql.Replace("$ROW$", "'44' and '45'");
			
			return sql.ToString();
		} 

		
		//Region or US total
		private string GetTotalData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc2.rownumber, fc2.columnnumber, fc1.*
					from (select formcellid, sum(cellvalue) sumcellvalue from(
					select z1.formcellid, z1.cellvalue from tsubmissiondata798 z1, 
					(select a1.submissionid, a2.agencyid,a2.revision
					from tsubmission798 a1, (SELECT w.AGENCYID, MAX(w.REVISION) REVISION FROM 
					(select t1.revision, t2.* from tsubmission798 t1,(SELECT TA.AgencyId 
						FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
						) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
							INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
							INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
						$AGENCYID$
						) t2 where t1.agencyid = t2.agencyid and
				t1.forcymonth =$CM$ and t1.statusid ='p' and t1.submissiontypeID ='CLOSE') w gROUP BY 
				w.AGENCYID) a2
				where a1.agencyid =a2.agencyid and a1.revision =a2.revision and 
				a1.forcymonth =$CM$ and a1.statusid ='p' and a1.submissiontypeID ='CLOSE') z2
				where z1.submissionid = z2.submissionid ) N group by formcellid ) fc1,
				TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				and fc2.rownumber between $ROW$ ORDER BY ROWNUMBER, columnnumber
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			
			if(Convert.ToInt32(locationId)==0)	//US total
				sql.Replace("$AGENCYID$","");
			else 
				sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
			
			if(cyMonth > 200209&& cyMonth <= 200909)
				sql.Replace("$ROW$", "'45' AND '46'");
			else
				sql.Replace("$ROW$", "'44' and '45'");
			
			return sql.ToString();
		} 

		protected void Outlay()
		{
			if((regionid ==-4)&&lb&&bo)
			{
				i=49;						//start second page
				lb = false;
			}
			if((regionid ==-2)&&la&&bo)
			{
				i=100;						//start third page
				la = false;
			}
			i++;
			i++;
		}

		
		
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = Convert.ToInt32(timeIn[0]);	//fisical year
			
			cyMonth = Convert.ToInt32(cy.ToString() + "09");	//forcymonth

		}

		
		
		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}

	}
}
