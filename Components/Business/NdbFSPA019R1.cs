/*
 * FSPA019R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbFSPA019R1.cs 2     6/05/13 2:30p Jshi $
 * Statistical Summary of Operations - FNS 388A
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA019R1: NdbReport 
	{
		protected int cyMonth;	//store selected time
		protected int prMonth;	//store previous time
		protected string regionId;	
		protected string cy;	//store selected time
		protected string cumonth;	//store selected month
		protected string premonth;	//store previous month
		protected int sheetNumber;
		
		
		DataSet ds;		//store regional states data
		DataSet dsp;	//store regional states No of Project
		DataSet dspt;	//store regional project total
		DataSet dsptp;	//store regional No of Project total
		DataSet dsret;	//store regional total
		DataSet dsus;	//stroe us project total
		DataSet dspus;	//store us No of Project total
		DataSet dstus;	//store us total;
		DataSet preds;	//store previous data
		DataTable tabletus;
		int nRowCounttus;
		DataTable tablept;
		int nRowCountpt;
		DataTable tableptp;
		int nRowCountptp;
		DataTable tableret;
		int nRowCountret;
		
		DataSet prdspt;		//store previous project total
		DataTable prtablept;
		int prnRowCountpt;
		
		DataSet prdsret;	//store previous regional total
		DataTable prtableret;
		int prnRowCountret;
		
		SAWorksheet sheet;
		private string[] reName = {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO","DOD"};
		private string[] regionName = {"NORTHEAST", "MID-ATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN PLAINS","WESTERN","DOD"};
		string con = NdbConfiguration.ConnectionString;
		
		protected string re;	//region name
		protected string res;	//region shortname
		protected string sname = "US";	//US sheet name
		
		public NdbFSPA019R1() 
		{
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA019R1.xlsx",false);
			
			dstus = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSTotalData(cyMonth)); 
			tabletus = dstus.Tables[0];
			nRowCounttus = tabletus.Rows.Count;
			
			if (nRowCounttus==0)
			{
				sheet= createOneSheet();
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				sheet.Cells[12,1].Value = "No data found for the selected criteria";		
			}
			else
			{
				dspt = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReProjectTotal(cyMonth,prMonth));
				tablept = dspt.Tables[0];
				nRowCountpt = tablept.Rows.Count;
				
				prdspt = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPrReProjectTotal(prMonth)); 
				prtablept = prdspt.Tables[0];
				prnRowCountpt = prtablept.Rows.Count;
				
				dsptp = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReProjectNo(cyMonth)); 
				tableptp = dsptp.Tables[0];
				nRowCountptp = tableptp.Rows.Count;
				
				dsret = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReTotalData(cyMonth));
				tableret = dsret.Tables[0];
				nRowCountret = tableret.Rows.Count;
				
				prdsret = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPrReTotalData(prMonth));
				prtableret = prdsret.Tables[0];
				prnRowCountret = prtableret.Rows.Count;
				
				for (int i = -8; i<= - 2; i++) 
					PutRegion(xlApp,i.ToString(), cyMonth); 
				
				PutUS(xlApp, cyMonth);
			}
			return xlApp;
		}

		
		//populate each regional data
		private void PutRegion(SAExcelApplication xl, string RegionId, int cyMonth) 
		{ 
			
			ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(RegionId,cyMonth,prMonth));
			preds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPreData(RegionId,prMonth)); 
			dsp = SqlAccess.ExecuteDataset(con, CommandType.Text, GetNoProject(RegionId,cyMonth)); 
				
			DataTable table1 = ds.Tables[0];
			int nRowCount = table1.Rows.Count;

			DataTable pretable = preds.Tables[0];
			int prenRowCount = pretable.Rows.Count;


			DataTable tablep = dsp.Tables[0];
			int nRowCountp = tablep.Rows.Count;

			string programId; 
			
			res = regionName[8+ Convert.ToInt32(RegionId)];
			sname = reName[8+ Convert.ToInt32(RegionId)];
			sheet= createOneSheet();
			sheet.Cells[2,1].Value = "Region: " + res;
				
			if (nRowCount==0)
			{
				return;
			}
			
			int row = 0;	//control the output data row
			int [] A = new int[10];	//store the multiple project state data
			int [] B = new int[2];	//store the multiple project state previous data
			string lprogramId ="";
			
			int np = 0;	//state has more than one project if greater than one
			 
			
			int lstateId = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4));	//last stateid
			string lstate = (string) table1.Rows[0].ItemArray.GetValue(3);	//last state
			sheet.Cells[11,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper(lstate); //upper case state name
			//sheet.Cells[11,1].Format.Font.Bold = 1; //CER1304
			lprogramId = (string) table1.Rows[0].ItemArray.GetValue(7);		//last project
			sheet.Cells[12,1].Value = lprogramId;
			//No of project 
			for(int indexp = 0; indexp < nRowCountp; indexp ++)
				if(lstateId == Convert.ToInt32(tablep.Rows[indexp].ItemArray.GetValue(1))
					&&lprogramId.Equals((string)tablep.Rows[indexp].ItemArray.GetValue(2)))
				{
					sheet.Cells[12,2].Value	= tablep.Rows[indexp].ItemArray.GetValue(3);
					break;
				}
			sheet.Cells[12,3].Value = "Persons";
			sheet.Cells[13,3].Value = "Households";
			sheet.Cells[12,4].Value =0;	//reset sheet data
			sheet.Cells[12,5].Value =0;
			sheet.Cells[13,4].Value =0;
			sheet.Cells[13,5].Value =0;
			sheet.Cells[12,9].Value =0;
			sheet.Cells[12,6].Value =0;
			sheet.Cells[13,6].Value =0;
			sheet.Cells[12,7].Value =0;
			sheet.Cells[13,7].Value =0;
			sheet.Cells[12,8].Value =0;
			sheet.Cells[13,8].Value =0;
			sheet.Cells[12,10].Value =0;
			sheet.Cells[13,11].Value =0;		//CER1304
			sheet.Cells[11,1].Format.Font.Bold = 1; //CER1304
			
			//previous data
			for(int preindex =0; preindex < prenRowCount; preindex ++)
			{
				if(lstateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
					&&lprogramId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
					&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("4"))
				{
					sheet.Cells[12,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
					B[0] = Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
				}
				if(lstateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
					&&lprogramId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
					&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("5"))
				{
					sheet.Cells[13,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
					B[1] = Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
				}
			}
			
			if(Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(8))==cyMonth) //first state
				np ++;
			
			for(int index = 0; index < nRowCount; index++)	//loop for each region data
			{
				int stateId = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(4)); 
				if(lstateId !=stateId)	//if go to next state
				{
					
					row = row + 4;
					
					//cer1304
					/*if(np>1)	//if has multiple projects
					{	
						if(row > 32)	//go to next page
						{
							sheet= createOneSheet();
							sheet.Cells[2,1].Value = "Region: " + res;
							row = 0;
						}
						
						sheet.Cells[11+ row ,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper(lstate) + "  TOTAL";
						sheet.Cells[11+ row ,3].Value = "Persons";
						sheet.Cells[12+ row ,3].Value = "Households";
						sheet.Cells[11+ row,4].Value = A[1];	//state total
						sheet.Cells[11+ row,5].Value = A[2];
						sheet.Cells[12+ row,4].Value = A[3];
						sheet.Cells[12+ row,5].Value = A[4];
						sheet.Cells[11+ row,9].Value = A[5];
						sheet.Cells[11+ row,6].Value = A[6];
						sheet.Cells[12+ row,6].Value = A[7];
						sheet.Cells[11+ row,7].Value = B[0];
						sheet.Cells[12+ row,7].Value = B[1];
						if(!(B[0]==0))
						{
							sheet.Cells[11+ row,8].Value =Convert.ToDouble((A[6]-B[0]))/Convert.ToDouble(B[0])*100;
						}
						if(!(B[1]==0))
							sheet.Cells[12+ row,8].Value =Convert.ToDouble((A[7]-B[1]))/Convert.ToDouble(B[1])*100;
						if(!(A[6]==0))
							sheet.Cells[11+ row,10].Value =Convert.ToDouble(A[5])/Convert.ToDouble(A[6]);
						if(!(A[7]==0))
							sheet.Cells[11+ row,11].Value =Convert.ToDouble(A[5])/Convert.ToDouble(A[7]);
						
						drawdash(sheet, row);	//draw dash
										
						np = 0;
						row = row + 3;
					
					}//end np */
					
					if(row > 32)
					{
						sheet= createOneSheet();
						sheet.Cells[2,1].Value = "Region: " + res;
						row = 0;
					}
					
					B[0] = 0;
					B[1] = 0;
					
					np =0;	//reset when start new state
					if(Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(8))==cyMonth)
						np ++;
					
					sheet.Cells[11+row ,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper((string) table1.Rows[index].ItemArray.GetValue(3));
					sheet.Cells[11+row, 1].Format.Font.Bold =1; //CER1304
					lstateId = stateId;
					lstate = (string) table1.Rows[index].ItemArray.GetValue(3);
					programId = (string) table1.Rows[index].ItemArray.GetValue(7); 
					sheet.Cells[12+ row ,1].Value = programId;
					//No of Project
					for(int indexp = 0; indexp < nRowCountp; indexp ++)
						if(stateId == Convert.ToInt32(tablep.Rows[indexp].ItemArray.GetValue(1))
							&&programId.Equals((string)tablep.Rows[indexp].ItemArray.GetValue(2)))
						{
							sheet.Cells[12 + row,2].Value	= tablep.Rows[indexp].ItemArray.GetValue(3);
							break;
						}
					
					sheet.Cells[12 + row ,3].Value = "Persons";
					sheet.Cells[13 + row ,3].Value = "Households";
					sheet.Cells[12 + row ,3].Format.Font.Bold = 0; //CER1304
					sheet.Cells[13 + row ,3].Format.Font.Bold = 0; //CER1304

					sheet.Cells[12+ row,4].Value =0;	//reset sheet data
					sheet.Cells[12+ row,5].Value =0;
					sheet.Cells[13+ row,4].Value =0;
					sheet.Cells[13+ row,5].Value =0;
					sheet.Cells[12+ row,9].Value =0;
					sheet.Cells[12+ row,6].Value =0;
					sheet.Cells[13+ row,6].Value =0;
					sheet.Cells[12+ row,7].Value =0;
					sheet.Cells[13+ row,7].Value =0;
					sheet.Cells[12+ row,8].Value =0;
					sheet.Cells[13+ row,8].Value =0;
					sheet.Cells[12+ row,10].Value =0;
					sheet.Cells[13+ row,11].Value =0;	//CER1304
					
					//previou data
					for(int preindex =0; preindex < prenRowCount; preindex ++)
					{
						if(stateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
							&&programId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
							&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("4"))
						{
							sheet.Cells[12 + row,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
							B[0] = B[0] + Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
						}
						if(stateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
							&&programId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
							&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("5"))
						{
							sheet.Cells[13 + row,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
							B[1] = B[1] + Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
						}
					}

					lprogramId = programId;
					for(int i =0; i<8; i++)
						A[i] =0;
					
				}//end of different stateid

				programId = (string) table1.Rows[index].ItemArray.GetValue(7); 
				if(!programId.Equals(lprogramId))
				{
					if(Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(8))==cyMonth)
						np++;
					
					row = row + 3;
					
					if(row > 32)
					{
						sheet= createOneSheet();
						sheet.Cells[2,1].Value = "Region: " + res;
						row = 0;
					}
					
					sheet.Cells[12 + row ,1].Value = programId;
					//No of Project
					for(int indexp = 0; indexp < nRowCountp; indexp ++)
						if(stateId == Convert.ToInt32(tablep.Rows[indexp].ItemArray.GetValue(1))
							&&programId.Equals((string)tablep.Rows[indexp].ItemArray.GetValue(2)))
						{
							sheet.Cells[12 + row,2].Value	= tablep.Rows[indexp].ItemArray.GetValue(3);
							break;
						}
						
					
					sheet.Cells[12+ row ,3].Value = "Persons";
					sheet.Cells[13+ row ,3].Value = "Households";
					sheet.Cells[12+ row,4].Value =0;
					sheet.Cells[12+ row,5].Value =0;
					sheet.Cells[13+ row,4].Value =0;
					sheet.Cells[13+ row,5].Value =0;
					sheet.Cells[12+ row,9].Value =0;
					sheet.Cells[12+ row,6].Value =0;
					sheet.Cells[13+ row,6].Value =0;
					sheet.Cells[12+ row,7].Value =0;
					sheet.Cells[13+ row,7].Value =0;
					sheet.Cells[12+ row,8].Value =0;
					sheet.Cells[13+ row,8].Value =0;
					sheet.Cells[12+ row,10].Value =0;
					sheet.Cells[13+ row,11].Value =0;	//CER1304
					
					//for previou data
					for(int preindex =0; preindex < prenRowCount; preindex ++)
					{
						
						if(stateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
							&&programId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
							&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("4"))
						{
							sheet.Cells[12 + row,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
							B[0] = B[0] + Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
						}
						if(stateId == Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(3))
							&&programId.Equals((string)pretable.Rows[preindex].ItemArray.GetValue(6))
							&&pretable.Rows[preindex].ItemArray.GetValue(0).Equals("5"))
						{
							sheet.Cells[13 + row,7].Value	= pretable.Rows[preindex].ItemArray.GetValue(5);
							B[1] = B[1] + Convert.ToInt32(pretable.Rows[preindex].ItemArray.GetValue(5));
						}
					}

					lprogramId = programId;
				} //end of different programId
				
				//pick the selected month data
				if(Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(8))==cyMonth)
				{
					if (table1.Rows[index].ItemArray.GetValue(0).Equals("2")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("4_1")))
					{
						sheet.Cells[12+ row,4].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[1] = A[1] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("2")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("4_2")))
					{
					
						sheet.Cells[12+ row,5].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[2] = A[2] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("2")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("5_1")))
					{
					
						sheet.Cells[13+ row,4].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[3] = A[3] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("2")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("5_2")))
					{
					
						sheet.Cells[13+ row,5].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[4] = A[4] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("2")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("6")))
					{
					
						sheet.Cells[12+ row,9].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[5] = A[5] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("3")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("4")))
					{
					
						sheet.Cells[12+ row,6].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[6] = A[6] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
						if(!(Convert.ToInt32(sheet.Cells[12+ row,7].Value)==0))	//change
							sheet.Cells[12+ row,8].Value = (Convert.ToDouble(sheet.Cells[12+ row,6].Value)-Convert.ToDouble(sheet.Cells[12+ row,7].Value))/
								Convert.ToDouble(sheet.Cells[12+ row,7].Value)*100;
						if(!(Convert.ToInt32(sheet.Cells[12+ row,6].Value)==0))	//average issuance persons
							sheet.Cells[12+ row,10].Value = Convert.ToDouble(sheet.Cells[12+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);
					}

					if (table1.Rows[index].ItemArray.GetValue(0).Equals("3")&&
						(table1.Rows[index].ItemArray.GetValue(1).Equals("5")))
					{
					
						sheet.Cells[13+ row,6].Value = table1.Rows[index].ItemArray.GetValue(6);
						A[7] = A[7] + Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(6));
						if(!(Convert.ToInt32(sheet.Cells[13+ row,7].Value)==0))
							sheet.Cells[13+ row,8].Value = (Convert.ToDouble(sheet.Cells[13+ row,6].Value)-Convert.ToDouble(sheet.Cells[13+ row,7].Value))/
								Convert.ToDouble(sheet.Cells[13+ row,7].Value)*100;
						if(!(Convert.ToInt32(sheet.Cells[13+ row,6].Value)==0))	//average issuance households
							sheet.Cells[13+ row,11].Value = Convert.ToDouble(sheet.Cells[12+ row,9].Value)/Convert.ToDouble(sheet.Cells[13+ row,6].Value);	//CER1304
					}
				}
				
				//CER1304
				//for last state
				/*if((np>1)&&(index == (nRowCount-1)))
				{	
					row = row + 4;
					
					if(row > 32)
					{
						sheet= createOneSheet();
						sheet.Cells[2,1].Value = "Region: " + res;
						row = 0;
					}
					
					sheet.Cells[11+ row ,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper(lstate) + "  TOTAL";
					sheet.Cells[11+ row ,3].Value = "Persons";
					sheet.Cells[12+ row ,3].Value = "Households";
					sheet.Cells[11+ row,4].Value = A[1];
					sheet.Cells[11+ row,5].Value = A[2];
					sheet.Cells[12+ row,4].Value = A[3];
					sheet.Cells[12+ row,5].Value = A[4];
					sheet.Cells[11+ row,9].Value = A[5];
					sheet.Cells[11+ row,6].Value = A[6];
					sheet.Cells[12+ row,6].Value = A[7];
					sheet.Cells[11+ row,7].Value = B[0];
					sheet.Cells[12+ row,7].Value = B[1];
					if(!(B[0]==0))
					{
						sheet.Cells[11+ row,8].Value =Convert.ToDouble((A[6]-B[0]))/Convert.ToDouble(B[0])*100;
					}
					if(!(B[1]==0))
						sheet.Cells[12+ row,8].Value =Convert.ToDouble((A[7]-B[1]))/Convert.ToDouble(B[1])*100;
					
					if(!(A[6]==0))
						sheet.Cells[11+ row,10].Value =Convert.ToDouble(A[5])/Convert.ToDouble(A[6]);
					if(!(A[7]==0))
						sheet.Cells[11+ row,11].Value =Convert.ToDouble(A[5])/Convert.ToDouble(A[7]);
						
					drawdash(sheet, row);
					
					np =0;
					for(int i =0; i<8; i++)
						A[i] =0;
					B[0] =0;
					B[1] =0;
					
				}//end of last state */

			}//loop for each region

			//regional total
			sheet= createOneSheet();
			lprogramId = (string) tablept.Rows[0].ItemArray.GetValue(5); 
			sheet.Cells[11,1].Value = lprogramId;
			int rnpa = 0;	//CER1304
			//No of Project
			for(int indexptp = 0; indexptp < nRowCountptp; indexptp ++)
				if(RegionId.Equals(tableptp.Rows[indexptp].ItemArray.GetValue(2).ToString())
					&&lprogramId.Equals(tableptp.Rows[indexptp].ItemArray.GetValue(1)))
				{
					sheet.Cells[11,2].Value	= tableptp.Rows[indexptp].ItemArray.GetValue(0);
					rnpa = (int)tableptp.Rows[indexptp].ItemArray.GetValue(0);	//CER1304
				}
		
			sheet.Cells[11,3].Value = "Persons";
			sheet.Cells[12,3].Value = "Households";
			sheet.Cells[11,4].Value =0;
			sheet.Cells[11,5].Value =0;
			sheet.Cells[12,4].Value =0;
			sheet.Cells[12,5].Value =0;
			sheet.Cells[11,9].Value =0;
			sheet.Cells[11,6].Value =0;
			sheet.Cells[12,6].Value =0;
			sheet.Cells[11,7].Value =0;
			sheet.Cells[12,7].Value =0;
			sheet.Cells[11,8].Value =0;
			sheet.Cells[12,8].Value =0;
			sheet.Cells[11,10].Value =0;
			sheet.Cells[12,11].Value =0;	//CER1304
			row = 0;
			
			for(int indexpt = 0; indexpt < nRowCountpt; indexpt++)	//loop for region project total
			{
				if(tablept.Rows[indexpt].ItemArray.GetValue(2).ToString().Equals(RegionId))
					if(tablept.Rows[indexpt].ItemArray.GetValue(5).Equals(lprogramId))
					{
						//previous data
						for(int prindexpt = 0; prindexpt < prnRowCountpt; prindexpt++)	
						{
							if(prtablept.Rows[prindexpt].ItemArray.GetValue(1).ToString().Equals(RegionId)
								&&prtablept.Rows[prindexpt].ItemArray.GetValue(4).Equals(lprogramId)
								&&prtablept.Rows[prindexpt].ItemArray.GetValue(0).Equals("4"))
								sheet.Cells[11+ row,7].Value = prtablept.Rows[prindexpt].ItemArray.GetValue(3);
							if(prtablept.Rows[prindexpt].ItemArray.GetValue(1).ToString().Equals(RegionId)
								&&prtablept.Rows[prindexpt].ItemArray.GetValue(4).Equals(lprogramId)
								&&prtablept.Rows[prindexpt].ItemArray.GetValue(0).Equals("5"))
								sheet.Cells[12+ row,7].Value = prtablept.Rows[prindexpt].ItemArray.GetValue(3);
						}

						//pick selected month data
						if(Convert.ToInt32(tablept.Rows[indexpt].ItemArray.GetValue(6))==cyMonth)
						{

							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("2")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("4_1"))
								sheet.Cells[11+ row,4].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("2")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("4_2"))
								sheet.Cells[11+ row,5].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("2")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("5_1"))
								sheet.Cells[12+ row,4].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("2")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("5_2"))
								sheet.Cells[12+ row,5].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("2")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("6"))
								sheet.Cells[11+ row,9].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("3")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("4"))
							{
								sheet.Cells[11+ row,6].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
								if(!(Convert.ToInt32(sheet.Cells[11+ row,7].Value)==0))
									sheet.Cells[11+ row,8].Value = (Convert.ToDouble(sheet.Cells[11+ row,6].Value)-Convert.ToDouble(sheet.Cells[11+ row,7].Value))/
										Convert.ToDouble(sheet.Cells[11+ row,7].Value)*100;
								if(!(Convert.ToInt32(sheet.Cells[11+ row,6].Value)==0))
									sheet.Cells[11+ row,10].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[11+ row,6].Value);
							}
							if (tablept.Rows[indexpt].ItemArray.GetValue(0).Equals("3")&&
								tablept.Rows[indexpt].ItemArray.GetValue(1).Equals("5"))
							{
								sheet.Cells[12+ row,6].Value = tablept.Rows[indexpt].ItemArray.GetValue(4);
								if(!(Convert.ToInt32(sheet.Cells[12+ row,7].Value)==0))
									sheet.Cells[12+ row,8].Value = (Convert.ToDouble(sheet.Cells[12+ row,6].Value)-Convert.ToDouble(sheet.Cells[12+ row,7].Value))/
										Convert.ToDouble(sheet.Cells[12+ row,7].Value)*100;
								if(!(Convert.ToInt32(sheet.Cells[12+ row,6].Value)==0))
									sheet.Cells[12+ row,11].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);	//CER1304
							}
						}
						
					}//end of different programId
					else
					{
						row = row + 3;
						lprogramId = (string)tablept.Rows[indexpt].ItemArray.GetValue(5);
						sheet.Cells[11 + row,1].Value = lprogramId;
						sheet.Cells[11+ row ,3].Value = "Persons";
						sheet.Cells[12+ row ,3].Value = "Households";
						sheet.Cells[11+ row,4].Value =0;
						sheet.Cells[11+ row,5].Value =0;
						sheet.Cells[12+ row,4].Value =0;
						sheet.Cells[12+ row,5].Value =0;
						sheet.Cells[11+ row,9].Value =0;
						sheet.Cells[11+ row,6].Value =0;
						sheet.Cells[12+ row,6].Value =0;
						sheet.Cells[11+ row,7].Value =0;
						sheet.Cells[12+ row,7].Value =0;
						sheet.Cells[11+ row,8].Value =0;
						sheet.Cells[12+ row,8].Value =0;
						sheet.Cells[11+ row,10].Value =0;
						sheet.Cells[12+ row,11].Value =0;	//CER1304
						
						indexpt = indexpt-1;
						//No of Project
						for(int indexptp = 0; indexptp < nRowCountptp; indexptp ++)
							if(RegionId.Equals(tableptp.Rows[indexptp].ItemArray.GetValue(2).ToString())
								&&lprogramId.Equals(tableptp.Rows[indexptp].ItemArray.GetValue(1)))
							{
								sheet.Cells[11 + row,2].Value	= tableptp.Rows[indexptp].ItemArray.GetValue(0);
								rnpa = rnpa + (int)tableptp.Rows[indexptp].ItemArray.GetValue(0);	//CER1304
							}

					}//end of else
			}//end of loop for region project total

			row = row + 3;
			sheet.Cells[11+row,1].Value = res + "  TOTAL";
            sheet.Cells[11+row ,3].Value = "Persons";
			sheet.Cells[12+row ,3].Value = "Households";
			sheet.Cells[11+row ,2].Value = rnpa;	//CER1304
			//CER1304
			for(int j = 1; j < 12; j ++)
			{
				sheet.Cells[11+row,j].Format.Font.Bold =1;
				sheet.Cells[12+row,j].Format.Font.Bold =1;
			}
			
			drawdash(sheet, row);
			
			for(int indexret = 0; indexret < nRowCountret; indexret++)	//loop for region total
			{
				if(tableret.Rows[indexret].ItemArray.GetValue(2).ToString().Equals(RegionId))
				{
					//previou data
					for(int prindexret = 0; prindexret < prnRowCountret; prindexret++)	
					{
						if(prtableret.Rows[prindexret].ItemArray.GetValue(1).ToString().Equals(RegionId)
							&&prtableret.Rows[prindexret].ItemArray.GetValue(0).Equals("4"))
							sheet.Cells[11+ row,7].Value = prtableret.Rows[prindexret].ItemArray.GetValue(3);
						if(prtableret.Rows[prindexret].ItemArray.GetValue(1).ToString().Equals(RegionId)
							&&prtableret.Rows[prindexret].ItemArray.GetValue(0).Equals("5"))
							sheet.Cells[12+ row,7].Value = prtableret.Rows[prindexret].ItemArray.GetValue(3);
					}
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("2")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("4_1"))
						sheet.Cells[11+ row,4].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("2")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("4_2"))
						sheet.Cells[11+ row,5].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("2")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("5_1"))
						sheet.Cells[12+ row,4].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("2")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("5_2"))
						sheet.Cells[12+ row,5].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("2")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("6"))
					{
						sheet.Cells[11+ row,9].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
						if(sheet.Cells[11+ row,6].Value!="" &&!(Convert.ToInt32(sheet.Cells[11+ row,6].Value)==0))	//cer 1456
							sheet.Cells[11+ row,10].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[11+ row,6].Value);
                        if (sheet.Cells[12 + row, 6].Value!="" &&(Convert.ToInt32(sheet.Cells[12 + row, 6].Value) == 0))
							sheet.Cells[12+ row,11].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);	//CER1304
					}
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("3")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("4"))
					{
						sheet.Cells[11+ row,6].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
						if(!(Convert.ToInt32(sheet.Cells[11+ row,7].Value)==0))
							sheet.Cells[11+ row,8].Value = (Convert.ToDouble(sheet.Cells[11+ row,6].Value)-Convert.ToDouble(sheet.Cells[11+ row,7].Value))/
								Convert.ToDouble(sheet.Cells[11+ row,7].Value)*100;
						if(!(Convert.ToInt32(sheet.Cells[11+ row,6].Value)==0))
							sheet.Cells[11+ row,10].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[11+ row,6].Value);
					
					}
					if (tableret.Rows[indexret].ItemArray.GetValue(0).Equals("3")&&
						tableret.Rows[indexret].ItemArray.GetValue(1).Equals("5"))
					{
						sheet.Cells[12+ row,6].Value = tableret.Rows[indexret].ItemArray.GetValue(4);
						if(!(Convert.ToInt32(sheet.Cells[12+ row,7].Value)==0))
							sheet.Cells[12+ row,8].Value = (Convert.ToDouble(sheet.Cells[12+ row,6].Value)-Convert.ToDouble(sheet.Cells[12+ row,7].Value))/
								Convert.ToDouble(sheet.Cells[12+ row,7].Value)*100;
						if(!(Convert.ToInt32(sheet.Cells[12+ row,6].Value)==0))
							sheet.Cells[12+ row,11].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);	//CER1304
					}
					
				}//end of if 
			}//end of loop for region total
	
		} //end of PutRegion

		
		//draw dash for total
		private void drawdash(SAWorksheet sheet, int row)
		{
			for(int i = 1; i < 12; i ++)
			{
				sheet.Cells[12 + row,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
				sheet.Cells[9 + row ,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			}
		
		}

		//output for US total
		private void PutUS(SAExcelApplication xl, int cyMonth) 
		{ 
			dsus = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSProjectTotal(cyMonth,prMonth)); 
			dspus = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSProjectNo(cyMonth)); 
			
			DataTable tableus = dsus.Tables[0];
			int nRowCountus = tableus.Rows.Count;

			DataTable tablepus = dspus.Tables[0];
			int nRowCountpus = tablepus.Rows.Count;
			
			//previous US project total
			DataSet prdsus = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPrUSProjectTotal(prMonth)); 
			//previous US total
			DataSet prdsust = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPrUSTotal(prMonth)); 
			
			DataTable prtableus = prdsus.Tables[0];
			int prnRowCountus = prtableus.Rows.Count;

			DataTable prtableust = prdsust.Tables[0];
			int prnRowCountust = prtableust.Rows.Count;

			sname = "US";
			sheet= createOneSheet();
			sheet.Cells[2,1].Value = "NATIONAL TOTAL";
			
			string lprogramId = (string) tableus.Rows[0].ItemArray.GetValue(4); 
			sheet.Cells[11,1].Value = lprogramId;
			
			//No of Project
			int unpa =0;	//CER1304
			for(int indexpus = 0; indexpus < nRowCountpus; indexpus ++)
				if(lprogramId.Equals(tablepus.Rows[indexpus].ItemArray.GetValue(1)))
				{
					sheet.Cells[11,2].Value	= tablepus.Rows[indexpus].ItemArray.GetValue(0);
					unpa = (int)tablepus.Rows[indexpus].ItemArray.GetValue(0);	//CER1304
				}
			
			sheet.Cells[11,3].Value = "Persons";
			sheet.Cells[12,3].Value = "Households";
			sheet.Cells[11,4].Value =0;
			sheet.Cells[11,5].Value =0;
			sheet.Cells[12,4].Value =0;
			sheet.Cells[12,5].Value =0;
			sheet.Cells[11,9].Value =0;
			sheet.Cells[11,6].Value =0;
			sheet.Cells[12,6].Value =0;
			sheet.Cells[11,7].Value =0;
			sheet.Cells[12,7].Value =0;
			sheet.Cells[11,8].Value =0;
			sheet.Cells[12,8].Value =0;
			sheet.Cells[11,10].Value =0;
			sheet.Cells[12,11].Value =0;	//CER1304
			int row = 0;
			
			for(int indexus = 0; indexus < nRowCountus; indexus++)	//loop for US project total
			{
				if(tableus.Rows[indexus].ItemArray.GetValue(4).Equals(lprogramId))
				{
					//previou data
					for(int prindexus = 0; prindexus < prnRowCountus; prindexus++)	
					{
						if(prtableus.Rows[prindexus].ItemArray.GetValue(0).Equals("4")
							&&prtableus.Rows[prindexus].ItemArray.GetValue(3).Equals(lprogramId))
							sheet.Cells[11+ row,7].Value = prtableus.Rows[prindexus].ItemArray.GetValue(2);
						if(prtableus.Rows[prindexus].ItemArray.GetValue(0).Equals("5")
							&&prtableus.Rows[prindexus].ItemArray.GetValue(3).Equals(lprogramId))
							sheet.Cells[12+ row,7].Value = prtableus.Rows[prindexus].ItemArray.GetValue(2);
					}
	
					//pick selected month data
					if(Convert.ToInt32(tableus.Rows[indexus].ItemArray.GetValue(5))==cyMonth)
					{
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("2")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("4_1"))
							sheet.Cells[11+ row,4].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("2")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("4_2"))
							sheet.Cells[11+ row,5].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("2")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("5_1"))
							sheet.Cells[12+ row,4].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("2")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("5_2"))
							sheet.Cells[12+ row,5].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("2")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("6"))
							sheet.Cells[11+ row,9].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("3")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("4"))
						{
							sheet.Cells[11+ row,6].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
							if(!(Convert.ToInt32(sheet.Cells[11+ row,7].Value)==0))
								sheet.Cells[11+ row,8].Value = (Convert.ToDouble(sheet.Cells[11+ row,6].Value)-Convert.ToDouble(sheet.Cells[11+ row,7].Value))/
									Convert.ToDouble(sheet.Cells[11+ row,7].Value)*100;
							if(!(Convert.ToInt32(sheet.Cells[11+ row,6].Value)==0))
								sheet.Cells[11+ row,10].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[11+ row,6].Value);
						}
						if (tableus.Rows[indexus].ItemArray.GetValue(0).Equals("3")&&
							tableus.Rows[indexus].ItemArray.GetValue(1).Equals("5"))
						{
							sheet.Cells[12+ row,6].Value = tableus.Rows[indexus].ItemArray.GetValue(3);
							if(!(Convert.ToInt32(sheet.Cells[12+ row,7].Value)==0))
								sheet.Cells[12+ row,8].Value = (Convert.ToDouble(sheet.Cells[12+ row,6].Value)-Convert.ToDouble(sheet.Cells[12+ row,7].Value))/
									Convert.ToDouble(sheet.Cells[12+ row,7].Value)*100;
							if(!(Convert.ToInt32(sheet.Cells[12+ row,6].Value)==0))
								sheet.Cells[12+ row,11].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);	//CER1304
						}
					}
					
				}
				else
				{
					row = row + 3;
					lprogramId = (string)tableus.Rows[indexus].ItemArray.GetValue(4);
					sheet.Cells[11 + row,1].Value = lprogramId;
					sheet.Cells[11+ row ,3].Value = "Persons";
					sheet.Cells[12+ row ,3].Value = "Households";
					sheet.Cells[11+ row,4].Value =0;
					sheet.Cells[11+ row,5].Value =0;
					sheet.Cells[12+ row,4].Value =0;
					sheet.Cells[12+ row,5].Value =0;
					sheet.Cells[11+ row,9].Value =0;
					sheet.Cells[11+ row,6].Value =0;
					sheet.Cells[12+ row,6].Value =0;
					sheet.Cells[11+ row,7].Value =0;
					sheet.Cells[12+ row,7].Value =0;
					sheet.Cells[11+ row,8].Value =0;
					sheet.Cells[12+ row,8].Value =0;
					sheet.Cells[11+ row,10].Value =0;
					sheet.Cells[12+ row,11].Value =0;	//CER1304
					indexus--;
					//No of Project
					for(int indexpus = 0; indexpus < nRowCountpus; indexpus ++)
						if(lprogramId.Equals(tablepus.Rows[indexpus].ItemArray.GetValue(1)))
						{
							sheet.Cells[11 + row,2].Value	= tablepus.Rows[indexpus].ItemArray.GetValue(0);
							unpa = unpa + (int)tablepus.Rows[indexpus].ItemArray.GetValue(0);	//CER1304
						}
				}//end of else
			}//end of loop for US project total

			row = row + 3;
			sheet.Cells[11 + row,1].Value = "NATIONAL TOTAL";
			sheet.Cells[11+ row ,3].Value = "Persons";
			sheet.Cells[12+ row ,3].Value = "Households";
			sheet.Cells[11+ row ,2].Value = unpa;	//CER1304
			//CER1304
			for(int j = 1; j < 12; j ++)
			{
				sheet.Cells[11+row,j].Format.Font.Bold =1;
				sheet.Cells[12+row,j].Format.Font.Bold =1;
			}
			
			drawdash(sheet, row);
			
			for(int indextus = 0; indextus < nRowCounttus; indextus++)	//loop for US total
			{
				//previou data
				for(int prindexust = 0; prindexust < prnRowCountust; prindexust++)	
				{
					if(prtableust.Rows[prindexust].ItemArray.GetValue(0).Equals("4"))
						sheet.Cells[11+ row,7].Value = prtableust.Rows[prindexust].ItemArray.GetValue(2);
					if(prtableust.Rows[prindexust].ItemArray.GetValue(0).Equals("5"))
						sheet.Cells[12+ row,7].Value = prtableust.Rows[prindexust].ItemArray.GetValue(2);
				}	
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("2")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("4_1"))
					sheet.Cells[11+ row,4].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("2")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("4_2"))
					sheet.Cells[11+ row,5].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("2")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("5_1"))
					sheet.Cells[12+ row,4].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("2")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("5_2"))
					sheet.Cells[12+ row,5].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("2")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("6"))
					sheet.Cells[11+ row,9].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("3")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("4"))
				{
					sheet.Cells[11+ row,6].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
					if(!(Convert.ToInt32(sheet.Cells[11+ row,7].Value)==0))
						sheet.Cells[11+ row,8].Value = (Convert.ToDouble(sheet.Cells[11+ row,6].Value)-Convert.ToDouble(sheet.Cells[11+ row,7].Value))/
							Convert.ToDouble(sheet.Cells[11+ row,7].Value)*100;
					if(!(Convert.ToInt32(sheet.Cells[11+ row,6].Value)==0))
						sheet.Cells[11+ row,10].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[11+ row,6].Value);
				}
				if (tabletus.Rows[indextus].ItemArray.GetValue(0).Equals("3")&&
					tabletus.Rows[indextus].ItemArray.GetValue(1).Equals("5"))
				{
					sheet.Cells[12+ row,6].Value = tabletus.Rows[indextus].ItemArray.GetValue(3);
					if(!(Convert.ToInt32(sheet.Cells[12+ row,7].Value)==0))
						sheet.Cells[12+ row,8].Value = (Convert.ToDouble(sheet.Cells[12+ row,6].Value)-Convert.ToDouble(sheet.Cells[12+ row,7].Value))/
							Convert.ToDouble(sheet.Cells[12+ row,7].Value)*100;
					if(!(Convert.ToInt32(sheet.Cells[12+ row,6].Value)==0))
						sheet.Cells[12+ row,11].Value = Convert.ToDouble(sheet.Cells[11+ row,9].Value)/Convert.ToDouble(sheet.Cells[12+ row,6].Value);	//CER1304
				}
			}//end of loop for US total

		}//end of PutUS

		
		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;

			sheet.Name = sheetNumber + sname;

			sheet.Cells[2,10].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[3,10].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			sheet.Cells[3,3].Value = getOnMonth(cy);
			sheet.Cells[7,4].Value = "Current Month(" + cumonth.Substring(0,3) + ")";
			sheet.Cells[7,7].Value = "Prior Period(" + premonth.Substring(0,3) + ")";
			
			//Clear border
			for(int i = 12; i < 49; i++)
				for(int j = 1; j < 12; j++)
				sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
			
			for ( int row = 11; row <= 47; row++) 
				for ( int col = 1; col <= 11; col++) 
				{
					sheet.Cells[row, col].ClearContents();
					sheet.Cells[row, col].Format.Font.Bold = 0; //CER1304
				}
			
			sheet.Cells[52,6].Value = "Page " + sheetNumber;
			return sheet; 
		}
	
		
		//get region each state data
		private string GetData(string locationId,int cyMonth, int prMonth) {

			StringBuilder sql = new StringBuilder(@" 
			select fc2.rownumber,fc2.columnnumber, fc1.*
			from (select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID,z2.forcymonth from 
			tsubmissiondata388A z1, 
			(select mm.forcymonth, SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			$AGENCYID$
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth in($CM$,$PM$) 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid 
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid order by stateid,programid,forcymonth desc
			"); 
		
				sql.Replace("$CM$", cyMonth.ToString());
				sql.Replace("$PM$", prMonth.ToString());
			
				if(Convert.ToInt32(locationId)==0)	//US 
					sql.Replace("$AGENCYID$","");	
				else if(Convert.ToInt32(locationId)<0)	//Region
					sql.Replace("$AGENCYID$", "WHERE R.REGIONID =" + locationId); 
				else
					sql.Replace("$AGENCYID$", "WHERE ST.STATEID =" + locationId); 
			
			return sql.ToString();
		} 

		
		//get previous regional data
		private string GetPreData(string locationId,int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.columnnumber, fc1.* from (
			select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			$AGENCYID$
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			
			) Z2 where z1.submissionid = z2.submissionid 
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid and fc2.rownumber = 3
			order by stateid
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


		//get region each state No of Project
		private string GetNoProject(string locationId,int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			SELECT STATE,STATEID, PROGRAMID, COUNT(LOOKUPID) NOPROJECT FROM(
			SELECT DISTINCT W.STATE, W.STATEID,W.PROGRAMID,W.LOOKUPID FROM(
			select Z2.STATE,Z2.STATEID,Z2.PROGRAMID,CONVERT(INT,Z1.lookupid) lookupid from 
			tsubmissiondatarow388A z1, 
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			$AGENCYID$
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
 			) Z2 where z1.submissionid = z2.submissionid ) W 
			) T GROUP BY STATE,STATEID,PROGRAMID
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

		
		//get all regional project data total
		private string GetReProjectTotal(int cyMonth, int prMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.rownumber,fc2.columnnumber, fc1.* from (
			select w.regionid, w.formcellid, sum(w.cellvalue) cellvalue, w.programid,w.forcymonth from 
			(select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID,z2.forcymonth from 
			tsubmissiondata388A z1, 
			(select mm.forcymonth, SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth in($CM$,$PM$) 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid ) w group by formcellid, regionid, programid,forcymonth
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
			order by regionid, programid, forcymonth desc
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$PM$", prMonth.ToString());
								
			return sql.ToString();
		} 


		//get all previous regional project total
		private string GetPrReProjectTotal(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.columnnumber, fc1.*
			from (select w.regionid, w.formcellid, sum(w.cellvalue) cellvalue, w.programid from 
			(select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1,
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid ) w group by formcellid, regionid, programid
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid and fc2.rownumber =3
			order by regionid, programid
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
								
			return sql.ToString();
		} 

		
		//get US No of Project total
		private string GetUSProjectNo(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			SELECT COUNT(LOOKUPID) NOPROJECT, PROGRAMID FROM(
			SELECT DISTINCT W.STATE, W.STATEID,W.PROGRAMID,W.LOOKUPID FROM(
			select Z2.STATE,Z2.STATEID,Z2.PROGRAMID,CONVERT(INT,Z1.lookupid) lookupid from 
			tsubmissiondatarow388A z1, 
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
 			) Z2 where z1.submissionid = z2.submissionid ) W 
			) T GROUP BY PROGRAMID

			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
								
			return sql.ToString();
		} 

		
		//get all regional total data
		private string GetReTotalData(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.rownumber,fc2.columnnumber, fc1.*
			from (select W.REGIONID, w.formcellid, sum(w.cellvalue) sumcellvalue from 
			(select Z2.Regionid, z2.State, Z2.Stateid, Z2.agencyid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select mm.PROGRAMID, mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid) W group by formcellid, REGIONID
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			return sql.ToString();
		} 

		
		//get all previou regional total data
		private string GetPrReTotalData(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.columnnumber, fc1.*
			from (select W.REGIONID, w.formcellid, sum(w.cellvalue) sumcellvalue from 
			(select Z2.Regionid, z2.State, Z2.Stateid, Z2.agencyid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select mm.PROGRAMID, mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid) W group by formcellid, REGIONID
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid and fc2.rownumber = 3
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			return sql.ToString();
		} 

		
		//get US total data
		private string GetUSTotalData(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.rownumber,fc2.columnnumber, fc1.*
			from (select w.formcellid, sum(w.cellvalue) sumcellvalue from 
			(select Z2.Regionid, z2.State, Z2.Stateid, Z2.agencyid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select mm.PROGRAMID, mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid) W group by formcellid
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			return sql.ToString();
		} 
		
		
		//get previous US total data
		private string GetPrUSTotal(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.columnnumber, fc1.*
			from (select w.formcellid, sum(w.cellvalue) sumcellvalue from 
			(select Z2.Regionid, z2.State, Z2.Stateid, Z2.agencyid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select mm.PROGRAMID, mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid) W group by formcellid
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid and fc2.rownumber=3
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			return sql.ToString();
		} 

		
		//get US project data total
		private string GetUSProjectTotal(int cyMonth, int prMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.rownumber,fc2.columnnumber, fc1.* from (
			select w.formcellid, sum(w.cellvalue) cellvalue, w.programid,w.forcymonth from 
			(select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID,z2.forcymonth from 
			tsubmissiondata388A z1,
			(select mm.forcymonth, SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth in($CM$,$PM$) 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid ) w group by formcellid, programid, forcymonth
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
			order by programid, forcymonth desc
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$PM$", prMonth.ToString());
			
			return sql.ToString();
		} 

		
		//get previous US project data total
		private string GetPrUSProjectTotal(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			select fc2.columnnumber, fc1.* from (
			select w.formcellid, sum(w.cellvalue) cellvalue, w.programid from 
			(select Z2.Regionid, z2.State, Z2.Stateid, z1.formcellid, z1.cellvalue,z2.PROGRAMID from 
			tsubmissiondata388A z1, 
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid,mm.name
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid,name) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
			) Z2 where z1.submissionid = z2.submissionid ) w group by formcellid, programid 
			) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid and fc2.rownumber =3
			order by programid
			"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
			
			return sql.ToString();
		} 
		
		
		//get all regional No of Project total
		private string GetReProjectNo(int cyMonth) 
		{

			StringBuilder sql = new StringBuilder(@" 
			SELECT COUNT(LOOKUPID) NOPROJECT,PROGRAMID,REGIONID  FROM(
			SELECT DISTINCT w.regionid,W.STATE, W.STATEID,W.PROGRAMID,W.LOOKUPID FROM(
			select z2.regionid,Z2.STATE,Z2.STATEID,Z2.PROGRAMID,CONVERT(INT,Z1.lookupid) lookupid
			from tsubmissiondatarow388A z1, 
			(select SUBSTRING(mm.PROGRAMID, 5,3) programid,mn.submissionid,mm.regionid,mm.state,mm.stateid,mm.agencyid
			from tsubmission388A MN, ( select t1.forcymonth,t1.programid,max(t1.revision) revision,t2.* 
			from tsubmission388A t1,(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId FROM ( 
			SELECT distinct AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '388A' 
			AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
			) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
			INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
			INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
			) t2 where t1.agencyid = t2.agencyid and t1.forcymonth = $CM$ 
			group by forcymonth,programid,regionid,state,stateid,t2.agencyid) mm
			WHERE mm.forcymonth = mn.forcymonth and mm.agencyid= mn.agencyid and
			mm.revision = mn.revision and mm.programid = mn.programid
 			) Z2 where z1.submissionid = z2.submissionid ) W 
			) T GROUP BY regionid, PROGRAMID ORDER BY REGIONID, PROGRAMID
					"); 
		
			sql.Replace("$CM$", cyMonth.ToString());
						
			return sql.ToString();
		} 


		//get cyMonth and prMonth
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = (string)timeIn[0];	//
			cyMonth = Convert.ToInt32(cy);	//forcymonth
			prMonth = lookup.GetCYMonth(cyMonth, -6);
		}


		//get printing string for oncymonth
		private string getOnMonth(string Max_OnCYMonth) 
		{
			int onCYMonth = Convert.ToInt32(Max_OnCYMonth==""?"0":Max_OnCYMonth);
			int n = onCYMonth % 100;
			int year = onCYMonth/100;
			cumonth = (new DateTime(1900,n,1)).ToString("MMMM").ToUpper();
			int prn = prMonth % 100;
			premonth = (new DateTime(1900,prn,1)).ToString("MMMM").ToUpper();
			return cumonth + " " + year.ToString();
		}



		protected override void GetLocationList() 
		{
			//string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//this.LocationList = locationIn[0].ToString();
			//locationId = locationIn[0].ToString();
		}

	}
}
