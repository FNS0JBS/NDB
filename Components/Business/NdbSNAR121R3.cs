/*
 * SNAR121R3
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR121R3.cs 5     9/20/13 2:48p Jshi $
 * Special WIC state agency financial management and participation report
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
//using System.Diagnostics;
using System.Collections;
using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;


namespace Ndb8.Business 
{

	public class NdbSNAR121R3: NdbReport 
	{
		protected int cyMonth;	//store selected month
		protected int monthCount;	//count month fro row 18 to 28
		protected int comonthCount;		//count page3 comments month
		protected int copmonthCount;	//count page3 compared month	
		string[] tmpStr, tmpStr2, tmpStr3;	//store the above month
		protected string locationId;	//code from menu
		protected string olocationId;	//store stateid
		protected string re;	//store regionid
		protected string forcym;	//store slected month
		int sheetNumber;
		int pfy;	//physical year
		string con = NdbConfiguration.ConnectionString;
		bool resum = false;	//region total
		bool ussum =false;	//us total
		bool all = false;	//populate all
		bool bo = false;	//oncymonth greater than forcymonth
		string stateLOC, IDCODE, agencyname;
		int pismonth;	//each pisical year start month
		int pismonth2;	//when bo is true 
		protected string onMonth;
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN","DOD"};
		
		DataSet ds11;
		int nRowCount11;	//ds11 row count
		
		
		public NdbSNAR121R3() 
		{
			sheetNumber = 0;
			onMonth = "";
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlApp = new SAExcelApplication();
			if(cyMonth<200910)
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR121.xlsx",false);
	
			else
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR121_09.xlsx",false);
			locationId = LocationIn.Replace(",","");
			long type =0;
			if("X".Equals(locationId))	//selected all
				all= true;
			else 
				type = Convert.ToInt64(locationId);
			pismonth = GetFiMonth(cyMonth);	//get physical year start month
			forcym = cyMonth.ToString();
			ds11 = SqlAccess.ExecuteDataset(con, CommandType.Text, totalOnMonth(cyMonth));	//get all agency oncymonth
			nRowCount11 = ds11.Tables[0].Rows.Count;
			if(all)	
			{
				PutUS();
				PutUSTotal(xlApp,cyMonth);
			}
			else if(type == 0)				//selected US
			{	
				PutUSTotal(xlApp,cyMonth);
			}
			else if (type < 0)				//selected regional
			{	
				PutRegion(xlApp,locationId, cyMonth);
				PutUSTotal(xlApp,cyMonth);
			}
			else if (type < 100)			//selected state
			{
				PutState(xlApp,locationId, cyMonth);
				PutTotal(xlApp, locationId, cyMonth);	//regional total
				PutUSTotal(xlApp,cyMonth);
			}
			return xlApp;
		}


		private void PutUS() 
		{ 
			for (int i = -8; i<= -2; i++) 
				PutRegion(xlApp,i.ToString(), cyMonth); 
		} 


		private void PutRegion(SAExcelApplication xl, string regionId, int cyMonth) 
		{
			string st = "select stateid from Tstate where regionid =" + regionId;
			DataSet stlist = SqlAccess.ExecuteDataset(con, CommandType.Text, st); 
			DataTable stl = stlist.Tables[0];
			int nRowCount = stl.Rows.Count; 
			string stateid=regionId;
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				stateid = stl.Rows[index][0].ToString(); 
				PutState(xl,stateid,cyMonth);
			}
			PutTotal(xl, stateid, cyMonth); 
		} 

	
		private void PutState(SAExcelApplication xl, string locationId, int cyMonth) 
		{ 
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetAgencyList(locationId,cyMonth)); 
			DataTable table1 = ds.Tables[0];
			bool mu =true;	//for multi agency in one state 
			string stName;
			string agencyId; 
			int nRowCount = table1.Rows.Count; 
			for(int index = 0; 	index < nRowCount; index ++) 
			{
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(3); 
				if (mu)
				{
					stName = (string) table1.Rows[index].ItemArray.GetValue(2); 
					mu =false;
				}
				else 
					stName = agencyId;
				PutAgency(xl, stName, agencyId, cyMonth);
			} 
			
		} 


		private void PutTotal(SAExcelApplication xl, string locationId, int cyMonth) 
		{ 
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRegionN(locationId)); 
			SAWorksheet sheet = createOneSheet(false);
			try
			{
				sheet.Name =(string) ds.Tables[0].Rows[0][0];
			}	
			catch{ sheet.Name = locationId;}
			re = ds.Tables[0].Rows[0][1].ToString();
			DataSet dsPart = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotal(re, cyMonth)); 
			resum = true;
			//if ( dsPart.Tables[0].Rows.Count > 0)
			if(onMonth.Equals(""))				//for No data condition
				onMonth = cyMonth.ToString();
			populateData(sheet, dsPart);  
			resum = false;
			bo = false;
		} 

		
		private void PutUSTotal(SAExcelApplication xl, int cyMonth) 
		{ 
			SAWorksheet sheet = createOneSheet(false);
			sheet.Name ="US";
			DataSet dsPart = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSTotal(cyMonth)); 
			ussum = true;
			onMonth = cyMonth.ToString();	//reset oncymonth
			//if ( dsPart.Tables[0].Rows.Count > 0)
			populateData(sheet, dsPart); 
			ussum = false;
			bo = false;
		} 

		
		//from selected state get region name
		private string GetRegionN(string locationId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select shortname, t1.regionId from tregion t1, (select regionid from tstate where stateid =$lId$) t2 where t1.regionid = t2.regionid
			"); 
			sql.Replace("$lId$", locationId); 
			return sql.ToString();
		} 
	

		
		private void PutAgency(SAExcelApplication xl, string sheetName, string locationId, int cyMonth) 
		{ 
			SAWorksheet sheet = createOneSheet(false);
			try
			{
				sheet.Name = sheetName; 
			}	
			catch{ sheet.Name = locationId;}
			olocationId =locationId;	//store stateid
			for(int qq =0; qq < nRowCount11; qq++)		//get oncymonth
				if(ds11.Tables[0].Rows[qq].ItemArray.GetValue(2).Equals(locationId))
					onMonth = ds11.Tables[0].Rows[qq][1].ToString();
			if(onMonth.Equals(""))
				onMonth = cyMonth.ToString();
			DataSet dsPart = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartD(locationId,cyMonth));
			DataSet ds2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetLoc(locationId,cyMonth));
			stateLOC = ds2.Tables[0].Rows[0][0].ToString();
			IDCODE = ds2.Tables[0].Rows[0][3].ToString();
			agencyname = ds2.Tables[0].Rows[0][1].ToString();
			//if ( dsPart.Tables[0].Rows.Count > 0)
			populateData(sheet, dsPart); 
		} 
	

		//create sheet
		private SAWorksheet createOneSheet(bool IsSummaryPage) 
		{
			if (sheetNumber > 0) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;
			//clear sheet content
			sheet.Cells[4,1].ClearContents();
			sheet.Cells[41,1].ClearContents();
			sheet.Cells[79,1].ClearContents();
			sheet.Cells[4,4].ClearContents();
			sheet.Cells[41,4].ClearContents();
			sheet.Cells[79,4].ClearContents();
			for ( int row = 8; row <= 20; row++)  
				for( int col =2; col<= 7; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 8; row <= 20; row++)  
				for( int col = 15; col<= 20; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 24; row <= 35; row++)  
				for( int col =2; col<= 19; col++)
					sheet.Cells[row,col].ClearContents();
			for( int col =2; col<= 14; col++)
				sheet.Cells[36,col].ClearContents();
			for( int col =17; col<= 19; col++)
				sheet.Cells[36,col].ClearContents();
			for ( int row = 45; row <= 58; row++)  
				for( int col =2; col<= 26; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 62; row <= 74; row++)  
				for( int col = 2; col<= 22; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 84; row <= 100; row++)  
				for( int col =4; col<= 7; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 105; row <= 118; row++)  
				for( int col =2; col<= 13; col++)
					sheet.Cells[row,col].ClearContents();
			
			return sheet; 
		}
	
		
		//get LOC, state name, shortname, agencyid, regionid
		private string GetLoc(string agencyId, int cyMonth)
		{
			
			
			
//                StringBuilder sql_old = new StringBuilder(@" 
//				select Q1.LOC, Q1.NAME, Q2.shortNAME, Q1.agencyid,Q2.regionid, Q1.state FROM (select m1.LOC, m1.name, m1.agencyid, m2.regionid , m1.state
//				from(select t1.LetterofCreditnumber LOC, t2.Name, t2.StateId, t2.agencyid, t2.state
//			FROM TLETTEROFCREDIT t1, tagency t2 where t1.agencyid = t2.agencyid and t2.agencyid = '$Id$'  
//				and t1.CYMONTHSTART < = $cyMonth$ AND t1.CYMONTHEND >= $cyMonth$ and PROGRAMID = 'WIC') m1, tstate m2 
//				where m1.stateid = m2.stateid )Q1, TREGION Q2 WHERE Q1.regionid = Q2.regionid");

                StringBuilder sql = new StringBuilder(@" 
				select Q1.LOC, Q1.NAME, Q2.shortNAME, Q1.agencyid,Q2.regionid, Q1.state 
				FROM 
				(select m1.LOC, m1.name, m1.agencyid, m2.regionid , m1.state
				from
				(select t1.LetterofCreditnumber LOC, t2.Name, t2.StateId, t2.agencyid, t2.state
				FROM  tagency t2 left join TLETTEROFCREDIT t1  
				on t1.agencyid = t2.agencyid and t1.CYMONTHSTART < = $cyMonth$ AND t1.CYMONTHEND >= $cyMonth$ and PROGRAMID = 'WIC'
				where t2.agencyid = '$Id$') m1, tstate m2 
				where m1.stateid = m2.stateid )Q1, TREGION Q2 
				WHERE Q1.regionid = Q2.regionid");

                
				sql.Replace("$Id$", agencyId); 
				sql.Replace("$cyMonth$", cyMonth.ToString()); 
				return sql.ToString();
			
		}	

	
		
		//populate data into sheet
		private void populateData(SAWorksheet sheet, DataSet ds1) 
		{	
			DataTable table1 = 	ds1.Tables[0];
			int nRowCount = table1.Rows.Count; 
			
			// PUT PAGE HEADER
			sheet.Cells[1,21].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[38,21].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[76,21].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();

			sheet.Cells[2,21].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			sheet.Cells[39,21].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			sheet.Cells[77,21].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			
			
			if(ussum)
			{
				sheet.Cells[3,1].Value = "NATIONAL TOTAL ";
				sheet.Cells[40,1].Value = "NATIONAL TOTAL ";
				sheet.Cells[78,1].Value = "NATIONAL TOTAL ";
				int maxre=0;	//store max us oncymonth
				for(int qq =0; qq < nRowCount11; qq++)
				{	
					int sonm = (int) ds11.Tables[0].Rows[qq][1];
					if(sonm > maxre)
						maxre = sonm;
				}
				if(maxre > Convert.ToInt32(onMonth))
				{
					bo = true;
					onMonth = maxre.ToString();
				}


			}
			else if(resum)
			{
				sheet.Cells[3,1].Value = "REGION TOTAL  " + regionName[Convert.ToInt32(re)+8];
				sheet.Cells[40,1].Value = "REGION TOTAL  " + regionName[Convert.ToInt32(re)+8];
				sheet.Cells[78,1].Value = "REGION TOTAL  " + regionName[Convert.ToInt32(re)+8];
				int maxre=0;	//store max region oncymonth
				for(int qq =0; qq < nRowCount11; qq++)
				{	
					int reb = Convert.ToInt32(ds11.Tables[0].Rows[qq].ItemArray.GetValue(0).ToString());
					if(reb == Convert.ToInt32(re))
					{	
						int son = (int) ds11.Tables[0].Rows[qq][1];
						if(son > maxre)
							maxre = son;
					}
				}
				if(maxre > Convert.ToInt32(onMonth))
				{
					bo = true;
					onMonth = maxre.ToString();
				}
				
			}
			else
			{
				sheet.Cells[3,1].Value = "STATE AGENCY  " + agencyname;
				sheet.Cells[40,1].Value = "STATE AGENCY  " + agencyname;
				sheet.Cells[78,1].Value = "STATE AGENCY  " + agencyname;
				sheet.Cells[4,1].Value = "LOC #: " + stateLOC;
				sheet.Cells[41,1].Value = "LOC #: " + stateLOC;
				sheet.Cells[79,1].Value = "LOC #: " + stateLOC;
				sheet.Cells[4,4].Value = "ID CODE: " + IDCODE;
				sheet.Cells[41,4].Value = "ID CODE: " + IDCODE;
				sheet.Cells[79,4].Value = "ID CODE: " + IDCODE;
			}
			sheet.Cells[4,11].Value = "FISCAL YEAR " + pfy;
			sheet.Cells[41,11].Value = "FISCAL YEAR " + pfy;
			sheet.Cells[79,11].Value = "FISCAL YEAR " + pfy;
			sheet.Cells[3,11].Value = "FOR " + getOnMonth(onMonth);
			sheet.Cells[40,11].Value = "FOR " + getOnMonth(onMonth);
			sheet.Cells[78,11].Value = "FOR " + getOnMonth(onMonth);
				
			if (nRowCount==0)
			{
				if(ussum)	// if US sum no data, show the following sentance
					sheet.Cells[5,2].Value = "No data found for the selected criteria";
				return;
			}	
			
				
			//row 1 to 18
			for (int row =1; row<4; row++)
				for(int col =1; col<14; col++)
				{
					for(int i=0; i<table1.Rows.Count; i++)
					{	
						if(row.ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{

							sheet.Cells[col+7,row*2].Value = table1.Rows[i].ItemArray.GetValue(1);
							table1.Rows[i].Delete();	//deleted selected row	
							table1.AcceptChanges();		//update table
							break;
						}
						else 
							sheet.Cells[col+7,row*2].Value ="";
					}
				}
			
			for (int row = 4; row<7; row++)
				for(int col=1; col<14; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if(row.ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+7,row*2+8].Value = table1.Rows[i].ItemArray.GetValue(1);
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else 
							sheet.Cells[col+7,row*2+8].Value="";
					}
			
			for (int row = 7; row<11; row++)
				for(int col=1; col<14; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if(row.ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+23,row*2-12].Value = table1.Rows[i].ItemArray.GetValue(1);
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else 
							sheet.Cells[col+23,row*2-12].Value ="";
					}
			
			for(int col=1; col<14; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("11".ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+23,11].Value = table1.Rows[i].ItemArray.GetValue(1);
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else 
						sheet.Cells[col+23,11].Value ="";
				}
			
			for(int col=1; col<14; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("12".ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+23,13].Value = table1.Rows[i].ItemArray.GetValue(1);
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else 
						sheet.Cells[col+23,13].Value ="";
				}
			
						
			for(int col=1; col<14; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("14".Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+23,17].Value = table1.Rows[i].ItemArray.GetValue(1);
						table1.Rows[i].Delete();
						table1.AcceptChanges();	
						break;
					}
					else 
						sheet.Cells[col+23,17].Value = "";
				}
            
            
            if(ussum||resum)
            {
                for (int col = 1; col < 13; col++)
                {
                    if (sheet.Cells[col + 23, 13].Value.Equals(""))
                        sheet.Cells[col + 23, 16].Value = "N";
                    else
                        if ((Convert.ToDecimal(sheet.Cells[col + 23, 13].Value) != Convert.ToDecimal(sheet.Cells[col + 23, 17].Value)))
                            sheet.Cells[col + 23, 16].Value = "N";
                        else
                            sheet.Cells[col + 23, 16].Value = "Y";
                }
            }
            else
            {  
            for (int col = 1; col < 14; col++)
                for (int i = 0; i < table1.Rows.Count; i++)
                {
                    if ("13".Equals(table1.Rows[i].ItemArray.GetValue(2))
                        && col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
                    {
                        if(Convert.ToInt32(table1.Rows[i].ItemArray.GetValue(1))==1)
                            sheet.Cells[col + 23, 16].Value = 'Y';
                        else
                            sheet.Cells[col + 23, 16].Value = 'N';
                        table1.Rows[i].Delete();
                        table1.AcceptChanges();
                        break;
                    }
                    //else
                    //    sheet.Cells[col + 23, 16].Value = "";
                }
            }
           
			
			
			int count =-1;
			for(int col=1; col<15; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("15A".Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+44,2].Value = table1.Rows[i].ItemArray.GetValue(1);
						count++;
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else 
						sheet.Cells[col+44,2].Value = "";
				}
			if(count!=-1)
                sheet.Cells[58, 2].Value = Convert.ToDecimal(sheet.Cells[57, 2].Value) / count;
			else
				sheet.Cells[58,2].Value = "";
			
			count =-1;
			for(int col=1; col<15; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("15B".Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+44,4].Value = table1.Rows[i].ItemArray.GetValue(1);
						count++;
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else
						sheet.Cells[col+44,4].Value ="";
				}
			if(count!=-1)
                sheet.Cells[58, 4].Value = Convert.ToDecimal(sheet.Cells[57, 4].Value) / count;
			else
				sheet.Cells[58,4].Value ="";
				
			count =-1;
			for(int col=1; col<15; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("15C".Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+44,6].Value = table1.Rows[i].ItemArray.GetValue(1);
						count++;
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else
						sheet.Cells[col+44,6].Value ="";
				}
			if(count!=-1)
                sheet.Cells[58, 6].Value = Convert.ToDecimal(sheet.Cells[57, 6].Value) / count;
			else
				sheet.Cells[58,6].Value = "";
			
			count =-1;
			for(int col=1; col<15; col++)
				for(int i=0; i<table1.Rows.Count; i++)
				{
					if("15D".Equals(table1.Rows[i].ItemArray.GetValue(2))
						&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
					{
						sheet.Cells[col+44,8].Value = table1.Rows[i].ItemArray.GetValue(1);
						count++;
						table1.Rows[i].Delete();
						table1.AcceptChanges();
						break;
					}
					else
						sheet.Cells[col+44,8].Value ="";
				}
			if(count!=-1)
                sheet.Cells[58, 8].Value = Convert.ToDecimal(sheet.Cells[57, 8].Value) / count;
            else
				sheet.Cells[58, 8].Value = "";


			//MAmara CER1617: new form version 200809
			if(cyMonth >= 200910)
			{
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("15E".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,11].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,11].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 11].Value = Convert.ToDecimal(sheet.Cells[57, 11].Value) / count;
				else
					sheet.Cells[58,11].Value = "";

				
				//16A
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("16A".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,13].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,13].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 13].Value = Convert.ToDecimal(sheet.Cells[57, 13].Value) / count;
				else
					sheet.Cells[58,13].Value = "";

				//16B
			
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("16B".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,16].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,16].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 16].Value = Convert.ToDecimal(sheet.Cells[57, 16].Value) / count;
				else
					sheet.Cells[58,16].Value = "";
				//16C
				
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("16C".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,18].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,18].Value ="";
					}
			
				if(count!=-1)
                    sheet.Cells[58, 18].Value = Convert.ToDecimal(sheet.Cells[57, 18].Value) / count;
				else
					sheet.Cells[58,18].Value = "";
				
				//16D
			
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("16D".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,20].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,20].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 20].Value = Convert.ToDecimal(sheet.Cells[57, 20].Value) / count;
				else
					sheet.Cells[58,20].Value = "";

			


				//17	
				
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("17".ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,22].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,22].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 22].Value = Convert.ToDecimal(sheet.Cells[57, 22].Value) / count;
				else
					sheet.Cells[58,22].Value = "";
			
			
				//18
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("18e".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,24].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,24].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 24].Value = Convert.ToDecimal(sheet.Cells[57, 24].Value) / count;
				else
					sheet.Cells[58,24].Value = "";

				
				//44
				if(cyMonth > 200306)	//row 44 only valid after 200306
				{
												
						for(int i=0; i<table1.Rows.Count; i++)
						{
							if("43".Equals(table1.Rows[i].ItemArray.GetValue(2))
								&&"C".Equals(table1.Rows[i].ItemArray.GetValue(3)))
							{
								sheet.Cells[57,26].Value = table1.Rows[i].ItemArray.GetValue(1);
								count++;
								//sheet.Cells[58,26].Value = (decimal)sheet.Cells[57,26].Value/11;
								table1.Rows[i].Delete();
								table1.AcceptChanges();
								break;

							}
							else
							
							{
								sheet.Cells[57,26].Value ="";
								sheet.Cells[58,26].Value ="";
							}
								
	
						}
				
				}
			}
				// end year if   
			else
			{
				
				for(int row = 16; row<18; row++)
				{
					count =-1;
					for(int col=1; col<14; col++)
						for(int i=0; i<table1.Rows.Count; i++)
						{
							if(row.ToString().Equals(table1.Rows[i].ItemArray.GetValue(2))
								&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
							{
								sheet.Cells[col+44,row*2-21].Value = table1.Rows[i].ItemArray.GetValue(1);
								count++;
								table1.Rows[i].Delete();
								table1.AcceptChanges();
								break;
							}
							else
								sheet.Cells[col+44,row*2-21].Value ="";
						}
					if(count!=-1)
                        sheet.Cells[58, row * 2 - 21].Value = Convert.ToDecimal(sheet.Cells[57, row * 2 - 21].Value) / count;
					else
						sheet.Cells[58,row*2-21].Value = "";
				}
			
				//18
				count =-1;
				for(int col=1; col<15; col++)
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("18e".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[col+44,16].Value = table1.Rows[i].ItemArray.GetValue(1);
							count++;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[col+44,16].Value ="";
					}
				if(count!=-1)
                    sheet.Cells[58, 16].Value = Convert.ToDecimal(sheet.Cells[57, 16].Value) / count;
				else
					sheet.Cells[58,16].Value = "";

				//44
				if(cyMonth > 200306)	//row 44 only valid after 200306
				{
					for(int col=1; col<10; col++)
						for(int i=0; i<table1.Rows.Count; i++)
						{
							if("44".Equals(table1.Rows[i].ItemArray.GetValue(2))
								&&col.ToString().Equals(table1.Rows[i].ItemArray.GetValue(3)))
							{
								sheet.Cells[col+44,18].Value = table1.Rows[i].ItemArray.GetValue(1);
								table1.Rows[i].Delete();
								table1.AcceptChanges();
								break;
							}
							else
								sheet.Cells[col+44,18].Value ="";
						}
					for(int i=0; i<table1.Rows.Count; i++)
					{
						if("44".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&"A".Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[55,18].Value = table1.Rows[i].ItemArray.GetValue(1);
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[55,18].Value ="";
						if("44".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&"B".Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[56,18].Value = table1.Rows[i].ItemArray.GetValue(1);
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[56,18].Value ="";
						if("44".Equals(table1.Rows[i].ItemArray.GetValue(2))
							&&"C".Equals(table1.Rows[i].ItemArray.GetValue(3)))
						{
							sheet.Cells[57,18].Value = table1.Rows[i].ItemArray.GetValue(1);
							//sheet.Cells[58,18].Value = (decimal)sheet.Cells[57,18].Value/11;
							table1.Rows[i].Delete();
							table1.AcceptChanges();
							break;
						}
						else
							sheet.Cells[57,18].Value ="";
					}
				}

					
			}
			
		
			
			
			DataSet dsds3=null;
			int recount;	//count agency for region and us total
			
			if (bo&&(resum||ussum))  //page 2 row 19 to 28
			{
				for(int h =81; h < 101; h++)	//eliminating the state comments part
					sheet.Cells.set_RowHeight(h,0);
				
						
				if(resum)
					dsds3 = SqlAccess.ExecuteDataset(con, CommandType.Text, forresum(re, Convert.ToInt32(forcym)));
				else
					dsds3 = SqlAccess.ExecuteDataset(con, CommandType.Text, forussum(Convert.ToInt32(forcym)));

				recount = dsds3.Tables[0].Rows.Count;
				
				for(int j =0; j<recount; j++)
				{
					string reonMonth = dsds3.Tables[0].Rows[j][0].ToString();
					string relocationId = dsds3.Tables[0].Rows[j][1].ToString();
					string reforcym = dsds3.Tables[0].Rows[j][2].ToString();
					GetMonthList(reonMonth);
					int oncym2 = Convert.ToInt32(reonMonth);
					int forcymh2 = Convert.ToInt32(reforcym);
					DataSet ds22;
					
					if(oncym2 > forcymh2)
					{
						pismonth2 = pismonth + 100;
						ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get29b(relocationId,reforcym, reonMonth));
					}
					else 
						ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get19b(relocationId,reforcym));
					DataTable table22 = ds22.Tables[0];
					
					for (int row =19; row < 29; row++)
					{
						int colindex;
						if(row<23) 
							colindex=row*2-36;
						else if(row>24) 
							colindex=row*2-34;
						else 
							colindex=row*2-35;
						int oncym = Convert.ToInt32(reonMonth);
						int forcymh = Convert.ToInt32(forcym);
						decimal la =0;
						
						for(int jj=0; jj<monthCount;jj++)
						{
							decimal be =0;
							for( int qq =0; qq < table22.Rows.Count; qq++)
								if (row.ToString().Equals(table22.Rows[qq].ItemArray.GetValue(1).ToString())
									&&tmpStr[jj].Equals(table22.Rows[qq].ItemArray.GetValue(2).ToString()))
								{
									la = (decimal)	ds22.Tables[0].Rows[qq].ItemArray.GetValue(0);
                                    if (jj == 0 && !sheet.Cells[74, colindex].Value.Equals(""))
                                        if (Convert.ToDouble(sheet.Cells[74, colindex].Value).Equals(0.0))
                                            sheet.Cells[74, colindex].Value = la;
                                        else
                                            sheet.Cells[74, colindex].Value = Convert.ToDecimal(sheet.Cells[74, colindex].Value) + la;
                                    break;
								}
								else 
									la =0;
							if(jj!=monthCount-1)
							{
								for( int qq =0; qq < table22.Rows.Count; qq++)
									if (row.ToString().Equals(table22.Rows[qq].ItemArray.GetValue(1).ToString())
										&&tmpStr[jj+1].Equals(table22.Rows[qq].ItemArray.GetValue(2).ToString()))
									{
										be = (decimal)	ds22.Tables[0].Rows[qq].ItemArray.GetValue(0);
										break;
									}
									else 
										be = 0;
                                if (la - be != 0 && !sheet.Cells[61 + monthCount - jj, colindex].Value.Equals(""))
									if (Convert.ToDouble(sheet.Cells[61+monthCount-jj,colindex].Value).Equals(0.0))
										sheet.Cells[61+monthCount-jj,colindex].Value=la-be;
									else
										sheet.Cells[61+monthCount-jj,colindex].Value=(decimal)sheet.Cells[61+monthCount-jj,colindex].Value+la-be;
							}
                            else if (la != 0 && !sheet.Cells[61 + monthCount - jj, colindex].Value.Equals(""))
								if (Convert.ToDouble(sheet.Cells[61+monthCount-jj,colindex].Value).Equals(0.0))
									sheet.Cells[61+monthCount-jj,colindex].Value=la;
								else 
									sheet.Cells[61+monthCount-jj,colindex].Value=(decimal)sheet.Cells[61+monthCount-jj,colindex].Value+la;
							
						}//for jj
					}//for row 
				
					//for page3 compare part
					GetComMonthList(reonMonth);
					count =-1;
					decimal sum =0;
					decimal sum1 =0;
					for(int col=1; col<13; col++)
						for(int i=0; i<table22.Rows.Count; i++)
						{
							if("18e".Equals(table22.Rows[i].ItemArray.GetValue(1).ToString())&&
								reonMonth.ToString().Equals(table22.Rows[i].ItemArray.GetValue(2).ToString())&&
								col.ToString().Equals(table22.Rows[i].ItemArray.GetValue(3).ToString()))
							{
								if(col< (copmonthCount+1) )
								{
									decimal laa = (decimal)table22.Rows[i].ItemArray.GetValue(0);
                                    if (!sheet.Cells[104 + col, 6].Value.Equals(""))
                                        if (Convert.ToDouble(sheet.Cells[104 + col, 6].Value).Equals(0.0))
                                            sheet.Cells[104 + col, 6].Value = laa;
                                        else
                                            sheet.Cells[104 + col, 6].Value = (decimal)sheet.Cells[104 + col, 6].Value + laa;
									sum = sum + laa;
									count++;
									
								}
								else
								{
									decimal lab = (decimal)table22.Rows[i].ItemArray.GetValue(0);
                                    if (!sheet.Cells[104 + col, 2].Value.Equals(""))
									    if(Convert.ToDouble(sheet.Cells[104+col,2].Value).Equals(0.0))
										    sheet.Cells[104+col,2].Value = table22.Rows[i].ItemArray.GetValue(0);
									    else 
										    sheet.Cells[104+col,2].Value = (decimal)sheet.Cells[104+col,2].Value + lab;
									    sum1 = sum1 + lab;
								}
								break;
							}//if
						}//for
					
					if(count!=-1)
					{
                        if (!sheet.Cells[117, 6].Value.Equals(""))
                            if (Convert.ToDouble(sheet.Cells[117, 6].Value).Equals(0.0))
                                sheet.Cells[117, 6].Value = sum;
                            else
                                sheet.Cells[117, 6].Value = (decimal)sheet.Cells[117, 6].Value + sum;
                        if (!sheet.Cells[118, 6].Value.Equals(""))
                            if (Convert.ToDouble(sheet.Cells[118, 6].Value).Equals(0.0))
                                sheet.Cells[118, 6].Value = sum / (count + 1);
                            else
                                sheet.Cells[118, 6].Value = (decimal)sheet.Cells[118, 6].Value + sum / (count + 1);
					}
				
					
					if(copmonthCount < 12)
					{
						for(int col = copmonthCount; col > 1; col--)
						{
							decimal lac =0;
							for(int i=0; i<table22.Rows.Count; i++)
								if("18e".Equals(table22.Rows[i].ItemArray.GetValue(1).ToString())&&
									tmpStr3[copmonthCount-col+1].ToString().Equals(table22.Rows[i].ItemArray.GetValue(2).ToString())&&
									col.ToString().Equals(table22.Rows[i].ItemArray.GetValue(3).ToString()))
									lac = (decimal)table22.Rows[i][0];
                            if (!sheet.Cells[104 + col, 2].Value.Equals(""))
							    if (Convert.ToDouble(sheet.Cells[104 + col,2].Value).Equals(0.0))
								    sheet.Cells[104 + col,2].Value = lac;
							    else 
								    sheet.Cells[104 + col,2].Value =(decimal)sheet.Cells[104 + col,2].Value+  lac;
							sum1 = sum1 + lac;
						}
                        if (!sheet.Cells[117, 2].Value.Equals(""))
						    if(Convert.ToDouble(sheet.Cells[117,2].Value).Equals(0.0))
							    sheet.Cells[117,2].Value = sum1;
						    else 
							    sheet.Cells[117,2].Value = (decimal)sheet.Cells[117,2].Value + sum1;
                        if (!sheet.Cells[118, 2].Value.Equals(""))
						    if(Convert.ToDouble(sheet.Cells[118,2].Value).Equals(0.0))
							    sheet.Cells[118,2].Value = sum1/11;
						    else 
							    sheet.Cells[118,2].Value = (decimal)sheet.Cells[118,2].Value + sum1/11;
					}//if
					else 
					{
						decimal sum3 =0;
						for(int w =0; w < copmonthCount -13 ; w++)
						{
							decimal lbb=0;
							for(int jj =0; jj<table22.Rows.Count; jj++)
								if("18e".Equals(table22.Rows[jj].ItemArray.GetValue(1).ToString())&&
									(12-w).ToString().Equals(table22.Rows[jj].ItemArray.GetValue(3).ToString())
									&&reonMonth.ToString().Equals(table22.Rows[jj].ItemArray.GetValue(2).ToString()))
									lbb = (decimal)table22.Rows[jj].ItemArray.GetValue(0);
							if(!sheet.Cells[116-w, 2].Value.Equals(""))
                                if(Convert.ToDouble(sheet.Cells[116-w, 2].Value).Equals(0.0))
								    sheet.Cells[116-w, 2].Value = lbb;
							    else
								    sheet.Cells[116-w, 2].Value = (decimal)sheet.Cells[116-w, 2].Value + lbb;
							sum3 = sum3 + lbb;
						}//for
                        if (!sheet.Cells[117, 2].Value.Equals(""))
                            if (Convert.ToDouble(sheet.Cells[117, 2].Value).Equals(0.0))
                                sheet.Cells[117, 2].Value = sum3;
                            else
                                sheet.Cells[117, 2].Value = (decimal)sheet.Cells[117, 2].Value + sum3;
                        if (!sheet.Cells[118, 2].Value.Equals(""))
                            if (Convert.ToDouble(sheet.Cells[118, 2].Value).Equals(0.0))
                                sheet.Cells[118, 2].Value = sum3 / 11;
                            else
                                sheet.Cells[118, 2].Value = (decimal)sheet.Cells[118, 2].Value + sum3 / 11;
					}//else			
				}//recount
			}//if sum
			else
			{
				GetMonthList(onMonth);
				int oncym = Convert.ToInt32(onMonth);
				int forcymh = Convert.ToInt32(forcym);
				if (oncym > forcymh)
					bo = true;
				DataSet ds22;
				DataSet ds23;
				if(resum)
				{
					for(int h =81; h <101; h++)
						sheet.Cells.set_RowHeight(h,0);
					ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get19bresum(re,forcym));
				//CER 1676 
					ds23 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotal19(re,Convert.ToInt32(forcym)));

				}
				else if(ussum)
				{
					for(int h =81; h <101; h++)
						sheet.Cells.set_RowHeight(h,0);
					ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get19bussum(forcym));
					//1676 edit
					ds23 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSTotal19(Convert.ToInt32(forcym)));

				}
				else if(bo)
				{
					for(int h =81; h <101; h++)
						sheet.Cells.set_RowHeight(h,13.5);
					pismonth2 = pismonth + 100;
					ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get29b(olocationId,forcym, onMonth));
					//1676 edit
					ds23 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartD19(olocationId,Convert.ToInt32(forcym)));


				}
				else 
				{
					for(int h =81; h <101; h++)
						sheet.Cells.set_RowHeight(h,13.5);
					ds22 = SqlAccess.ExecuteDataset(con, CommandType.Text, Get19b(olocationId,forcym));
					//CER 1676
					ds23 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartD19(olocationId,Convert.ToInt32(forcym)));
					
				}
				DataTable table22 = 	ds22.Tables[0];
				DataTable table23 = ds23.Tables[0];
				
				for (int row =19; row < 29; row++)
				{
					int colindex;
					if(row<23) 
						colindex=row*2-36;
					else if(row>24) 
						colindex=row*2-34;
					else 
						colindex=row*2-35;
					
					decimal la =0;
				

				
					
					for(int j=0; j<monthCount;j++)
					{
						decimal be =0;
						for( int qq =0; qq < table22.Rows.Count; qq++)
							if (row.ToString().Equals(table22.Rows[qq].ItemArray.GetValue(1).ToString())
								&&tmpStr[j].Equals(table22.Rows[qq].ItemArray.GetValue(2).ToString()))
							{
								la = (decimal)	ds22.Tables[0].Rows[qq].ItemArray.GetValue(0);
							
								if(j==0)
									sheet.Cells[74,colindex].Value = la;
								break;
							}
							else 
								la =0;

						//CER1676: NEW FORM VERSION 08-09
						
						if(Convert.ToInt32(cyMonth)<200910)
						{
						
							if(j!=monthCount-1)
							{
								for( int qq =0; qq < table22.Rows.Count; qq++)
									if (row.ToString().Equals(table22.Rows[qq].ItemArray.GetValue(1).ToString())
										&&tmpStr[j+1].Equals(table22.Rows[qq].ItemArray.GetValue(2).ToString()))
									{

										be = (decimal)	ds22.Tables[0].Rows[qq].ItemArray.GetValue(0);
										break;
									}
									else 
										be = 0;

								if(la-be!=0)
									sheet.Cells[61+monthCount-j,colindex].Value=la-be;
							}
							else if(la!=0)
								sheet.Cells[61+monthCount-j,colindex].Value=la;
						}
                        if (Convert.ToInt32(cyMonth) >= 201210)
                        {
                            if (j != monthCount - 1)
                            {
                                for (int qq = 0; qq < table22.Rows.Count; qq++)
                                    if (row.ToString().Equals(table22.Rows[qq].ItemArray.GetValue(1).ToString())
                                        && tmpStr[j + 1].Equals(table22.Rows[qq].ItemArray.GetValue(2).ToString()) &&(row.ToString()=="20" || row.ToString()=="27"))
                                    {

                                        be = (decimal)ds22.Tables[0].Rows[qq].ItemArray.GetValue(0);
                                        break;
                                    }
                                    else
                                        be = 0;

                                if (la - be != 0)
                                    sheet.Cells[61 + monthCount - j, colindex].Value = la - be;
                            }
                            else if (la != 0)
                                sheet.Cells[61 + monthCount - j, colindex].Value = la;
                        }


					} //for
				 }//for row 19 to 28 

				//Map data onto the sheet
				if(Convert.ToInt32(cyMonth)>=200910)
				 {
							for (int c23=0; c23<table23.Rows.Count; c23++)
							{
								string row23 = table23.Rows[c23].ItemArray.GetValue(2).ToString();
								string col23 = table23.Rows[c23].ItemArray.GetValue(3).ToString();
                                decimal cellValue23 = (decimal)table23.Rows[c23].ItemArray.GetValue(1);
								string qMonth = forcym.Substring(4);
												
								
								{
									int nRow = 61+Convert.ToInt32(col23);
									switch(row23)
									{
										case"19":
											sheet.Cells[nRow,2].Value =cellValue23;
											break;
										case"20":
                                            if (Convert.ToInt32(cyMonth) < 201210)
                                            {
                                                sheet.Cells[nRow, 4].Value = cellValue23;
                                            }
											break;

                                        case "21":
                                            if (Convert.ToInt32(cyMonth) < 201210)
                                            {
                                                sheet.Cells[nRow, 6].Value = cellValue23;
                                            }
                                            break;
										case"22":
											sheet.Cells[nRow,8].Value =cellValue23;
											break;
										case"23":
											sheet.Cells[nRow,11].Value =cellValue23;
											break;
										case"24":
											sheet.Cells[nRow,13].Value =cellValue23;
											break;
										case"25":
											sheet.Cells[nRow,16].Value =cellValue23;
											break;
										case"26":
                                            if (Convert.ToInt32(cyMonth) < 201210)
                                            {
                                                sheet.Cells[nRow, 18].Value = cellValue23;
                                            }
											break;
										case"27":
                                            if (Convert.ToInt32(cyMonth) < 201210)
                                            {
                                                sheet.Cells[nRow, 20].Value = cellValue23;
                                            }
											
											break;
										case"28":
                                            if (Convert.ToInt32(cyMonth) < 201210)
                                            {
                                                sheet.Cells[nRow, 22].Value = cellValue23;
                                            }
											
											break;
									}
								}
							}
						}

					


			
			
				//Page 3 state comments
				if (!ussum&&!resum)
				{
					for ( int row = 84; row <= 100; row++)  
						for( int col =4; col<7; col++)
							sheet.Cells[row,col].ClearContents();
					GetCoMonthList(onMonth);	//get comments month
				
					for(int j3=0; j3<comonthCount;j3++)
					{
						DataSet ds4;
						if(comonthCount >12 && (j3 < comonthCount-12))
							ds4 = SqlAccess.ExecuteDataset(con, CommandType.Text, commA(olocationId,forcym, tmpStr2[j3]));
						else 
							ds4 = SqlAccess.ExecuteDataset(con, CommandType.Text, commB(olocationId,tmpStr2[j3])); 
						if(comonthCount > 12)
							sheet.Cells[100-j3-17+comonthCount,4].Value = tmpStr2[j3].Substring(0,4);
						else 
							sheet.Cells[100-j3-17+comonthCount,4].Value = tmpStr2[j3].Substring(0,4);
						if(ds4.Tables[0].Rows.Count!=0)
							if(comonthCount > 12)
								sheet.Cells[100-j3-17+comonthCount,6].Value = ds4.Tables[0].Rows[0][0];
							else 
								sheet.Cells[100-j3-17+comonthCount,6].Value = ds4.Tables[0].Rows[0][0];
					}
				}
				
				//Page 3 comparison
				
				
				GetComMonthList(onMonth);
			
				count =-1;
				decimal sum =0;
				decimal sum1 =0;
				for(int col=1; col<13; col++)
					for(int i=0; i<table22.Rows.Count; i++)
					{
						if("18e".Equals(table22.Rows[i].ItemArray.GetValue(1).ToString())&&
							onMonth.ToString().Equals(table22.Rows[i].ItemArray.GetValue(2).ToString())&&
							col.ToString().Equals(table22.Rows[i].ItemArray.GetValue(3).ToString()))
						{
							if(col< (copmonthCount+1) )
							{
								sheet.Cells[104+col,6].Value = table22.Rows[i].ItemArray.GetValue(0);
								sum = sum + (decimal)table22.Rows[i].ItemArray.GetValue(0);
								count++;
							}
							else
							{
								sheet.Cells[104+col,2].Value = table22.Rows[i].ItemArray.GetValue(0);
								sum1 = sum1 + (decimal)table22.Rows[i].ItemArray.GetValue(0);
							}
						
							table22.Rows[i].Delete();
							table22.AcceptChanges();
							break;
						}
					}
				if(count!=-1)
				{
					sheet.Cells[117,6].Value = sum;
					sheet.Cells[118,6].Value = sum/(count+1);
				}
				
				else
					sheet.Cells[118,16].Value = "";
				
				if(copmonthCount < 12)
				{
					for(int col = copmonthCount; col > 1; col--)
					{
						for(int i=0; i<table22.Rows.Count; i++)
							if("18e".Equals(table22.Rows[i].ItemArray.GetValue(1).ToString())&&
								tmpStr3[copmonthCount-col+1].ToString().Equals(table22.Rows[i].ItemArray.GetValue(2).ToString())&&
								col.ToString().Equals(table22.Rows[i].ItemArray.GetValue(3).ToString()))
							{
								sheet.Cells[104 + col,2].Value = table22.Rows[i][0];
								sum1 = sum1 + (decimal)table22.Rows[i][0];
								break;
							}

					}
					sheet.Cells[118, 2].Value = sum1/11;
					sheet.Cells[117, 2].Value = sum1;
				}
				else 
				{
					decimal sum3 =0;
					for(int w =0; w < copmonthCount -13 ; w++)
					{
						sheet.Cells[116-w, 2].Value = sheet.Cells[116-w, 6].Value;
                        if (sheet.Cells[116 - w, 2].Value != null && !sheet.Cells[116 - w, 2].Value.Equals(""))		//CER1347
                            sum3 = sum3 + Convert.ToDecimal(sheet.Cells[116 - w, 2].Value);
					
					}
					sheet.Cells[117, 2].Value = sum3;
					sheet.Cells[118, 2].Value = sum3/11;
				
				}			
			}//else sum
		
			//caluate difference between projected and acutal
			for(int q = 106 ; q < 117 ; q++)
			{
                if (!sheet.Cells[q, 2].Value.Equals("") && !sheet.Cells[q, 6].Value.Equals("") && !(Convert.ToDouble(sheet.Cells[q, 2].Value).Equals(0.0)) && !(Convert.ToDouble(sheet.Cells[q, 6].Value).Equals(0.0)) &&
                    !Convert.ToDouble(sheet.Cells[q, 2].Value).Equals(Convert.ToDouble(sheet.Cells[q, 6].Value)))
                {
                    decimal pr = Convert.ToDecimal(sheet.Cells[q, 2].Value);
                    decimal ac = Convert.ToDecimal(sheet.Cells[q, 6].Value);
					sheet.Cells[q,11].Value = (ac-pr)*100/pr;
				}
			}
				
		}//end populate

		
		
		//get comments
		private string commA(string locationId, string forcymn, string oncymn) 
		{
			StringBuilder sql = new StringBuilder(@" 
			select as1.note from tsubmission798 as1,
			(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
			(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
			(select fc2.oncymonth maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
			(select max(forcymonth) forcymonth from Tsubmission798 where agencyid = '$AGENCYID$' and statusid ='p' and forcymonth 
				between $SM$ and $CM$) fc1 where agencyid = '$AGENCYID$' and fc2.statusid ='p' and
				fc2.forcymonth =fc1.forcymonth and oncymonth = $OM$
			) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
				al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
				where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
				vi1.statusid ='p' and vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
				group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
				)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
				as1.oncymonth =as2.maxoncymonth and
				as1.statusid = 'p'and 
				as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				and as1.revision = as2.maxrevision 
				"); 
			sql.Replace("$CM$", forcymn);
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$OM$", oncymn);
			sql.Replace("$AGENCYID$", locationId); 
			
			return sql.ToString();
		} 

		
		//get comments when bo is true
		private string commB(string locationId, string forcymn) 
		{
			StringBuilder sql = new StringBuilder(@" 
			select as1.note from tsubmission798 as1,
			(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
			(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
			( select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
			(select max(forcymonth) forcymonth from Tsubmission798 where agencyid = '$AGENCYID$' and statusid ='p' and forcymonth 
			between $SM$ and $CM$) fc1 where agencyid = '$AGENCYID$' and fc2.statusid = 'p' and 
			fc2.forcymonth =fc1.forcymonth group by agencyid, fc1.forcymonth
			) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
			al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
			where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
			vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
			group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
			)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
			as1.oncymonth =as2.maxoncymonth and as1.statusid = 'p' and 
			as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
			and as1.revision = as2.maxrevision
			"); 
			sql.Replace("$CM$", forcymn);
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$AGENCYID$", locationId); 
			
			return sql.ToString();
		} 


		//get report month for row 19 to 28
		protected void GetMonthList(String onMonth) 
		{
			tmpStr = new string[12];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				monthCount = cyMonth-9;
			else 
				monthCount = cyMonth+3;
			this.TimeList = onMonth + "," ;
			for(int i=1; i<monthCount; i++)
			{
				int pm = lookup.GetCYMonth(cm, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			tmpStr = this.TimeList.Split(new Char[] {','});
			return;
		}

		
		//get month list for comments
		protected void GetCoMonthList(String onMonth) 
		{
			tmpStr2 = new string[17];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth.Substring(0,4));
			int cmn = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				comonthCount = cyMonth-9;
			else 
				comonthCount = cyMonth+3;
			this.TimeList = onMonth + "," ;
			for(int i=1; i<comonthCount; i++)
			{
				int pm = lookup.GetCYMonth(cmn, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			int forcy = Convert.ToInt32(forcym.Substring(0,4));
			int forcymn = Convert.ToInt32(forcym);
			if(cm > forcy)
			{
				comonthCount = comonthCount + 12 ;
				for(int i=0; i<12; i++)
				{
					int pm = lookup.GetCYMonth(forcymn, -i);
					this.TimeList = this.TimeList + pm.ToString() + "," ;
				}

			}
			tmpStr2 = this.TimeList.Split(new Char[] {','});
			return;
		}

		
		//get page3 compare part month list
		protected void GetComMonthList(String onMonth) 
		{
			int monthCount2;
			tmpStr3 = new string[12];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				monthCount2 = cyMonth-9;
			else 
				monthCount2 = cyMonth+3;
			this.TimeList = onMonth + "," ;
			
			int cym = Convert.ToInt32(forcym);
			if(cm > cym)
			{
				copmonthCount = monthCount2 + 12;
				monthCount2 =12;
				cm = cym;
			}
			else 
				copmonthCount = monthCount2;
			for(int i=1; i<monthCount2; i++)
			{
				int pm = lookup.GetCYMonth(cm, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			tmpStr3 = this.TimeList.Split(new Char[] {','});
			return;
		}


		//get physical year start month
		protected int GetFiMonth(int cyMonth) 
		{
			int monthC;
			if(cyMonth > 9999)
			{
				int cy = Convert.ToInt32(cyMonth.ToString().Substring(4));
				if (cy>9)
					monthC = cy-9;
				else 
					monthC = cy+3;
				return lookup.GetCYMonth(cyMonth, 1-monthC);
			}
			else
				return Convert.ToInt32(cyMonth-1 + "10");
			
		}

		
		//get row 1 to 18 state data
		private string GetPartD(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.cellvalue, fc2.rownumber, fc2.columnnumber 
				from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
				(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
				(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
				(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
				(select max(forcymonth) forcymonth from Tsubmission798 where agencyid = '$AGENCYID$' and statusid ='p' and forcymonth 
				between $SM$ and $CM$) fc1 where agencyid = '$AGENCYID$' and fc2.forcymonth =fc1.forcymonth group by agencyid, fc1.forcymonth
				) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
				al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
				where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
				vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
				group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
				)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
				as1.oncymonth =as2.maxoncymonth and as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				and as1.revision = as2.maxrevision) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid ) fc1, 
				TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$AGENCYID$", locationId); 
			return sql.ToString();
		} 

		//get row 19 to 28 state data
		private string GetPartD19(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.cellvalue, fc2.rownumber, fc2.columnnumber 
				from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
				(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
				(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
				(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
				(select max(forcymonth) forcymonth from Tsubmission798 where agencyid = '$AGENCYID$' and statusid ='p' and forcymonth 
				between $SM$ and $CM$) fc1 where agencyid = '$AGENCYID$' and fc2.forcymonth =fc1.forcymonth group by agencyid, fc1.forcymonth
				) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
				al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
				where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
				vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
				group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
				)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
				as1.oncymonth =as2.maxoncymonth and as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				and as1.revision = as2.maxrevision) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid ) fc1, 
				TFormcell fc2 where fc1.formcellid = fc2.formcellid AND fc2.rownumber BETWEEN '19' AND '28'
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$AGENCYID$", locationId); 
			return sql.ToString();
		} 
																
		//get all agencyid maxoncymonth
		private string totalOnMonth(int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select ww1.regionid, ww2.maxoncymonth, ww2.agencyid, ww2.stateid from tstate ww1, 
				(select qq1.stateid, qq2.maxoncymonth, qq2.agencyid from tAgency qq1, 
				(select max(fc2.oncymonth) maxoncymonth, fc1.agencyid from Tsubmission798 fc2, 
				(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in 
				(SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd)
				and statusid ='p' and forcymonth between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth
				and fc1.agencyid = fc2.agencyid group by fc1.agencyid) qq2 where qq1.agencyid = qq2.agencyid) ww2 where ww1.stateid = ww2.stateid
				order by ww2.stateid
			");
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			
			return sql.ToString();
		} 

		
		//region sum
		private string forresum(string regionId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@"
				select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
				(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in (select TA.AgencyId from (SELECT AGENCYID FROM 
				TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
				) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID WHERE R.REGIONID = $RR$	) 
				and statusid ='p' and forcymonth 
				between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and fc1.agencyid = fc2.agencyid group by fc2.agencyid, fc1.forcymonth
			"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$RR$", regionId);
			sql.Replace("$SM$", pismonth.ToString());
			
			return sql.ToString();
		} 

		
		//us sum
		private string forussum(int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@"
				select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
				(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in (SELECT AGENCYID FROM 
				TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
				)  and statusid ='p' and forcymonth between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and fc1.agencyid = fc2.agencyid group by fc2.agencyid, fc1.forcymonth
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			return sql.ToString();
		} 

		
		//get row 19 to 28 state data
		private string Get19b(string locationId, string cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select max(cellvalue) cellvalue, rownumber, forcymonth, columnnumber from 
				(select fc1.formcellid, fc1.cellvalue, fc2.rownumber, fc2.columnnumber, fc1.forcymonth
				from (select Formcellid, cellvalue, ts2.forcymonth from (
				select qq1.submissionid,qq1.forcymonth from tsubmission798 qq1,( 
				select as1.agencyid, max(as1.revision) maxrevision, as2.forcymonth from tsubmission798 as1 inner join (
				select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
				( select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
				(select cymonth forcymonth from tcymonth where cymonth between $SM$ and 
				(select max(forcymonth) maxforcymonth from Tsubmission798 where agencyid = '$AGENCYID$' and statusid = 'p' and forcymonth 
				between $SM$ and $CM$)
				) fc1 where agencyid = '$AGENCYID$' and fc2.forcymonth =fc1.forcymonth
				and statusid ='p' group by agencyid, fc1.forcymonth
				)as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
				al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth) as as2 on
				as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
				as1.oncymonth =as2.maxoncymonth and as1.statusid ='p' and 
				as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				group by as1.agencyid , as2.forcymonth) qq2 where qq1.agencyid = qq2.agencyid and 
				qq1.revision = qq2.maxrevision and qq1.forcymonth = qq2.forcymonth
				and qq1.statusid ='p' ) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid 
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid
				) ds where rownumber between '18e' and '28' $COL$ group by rownumber, forcymonth, columnnumber
				order by rownumber, forcymonth desc
			"); 
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$AGENCYID$", locationId); 
			
			//Mamara CER1617: new form version 200809
			if(Convert.ToInt32(cyMonth)>=200910)
				sql.Replace("$COL$"," and columnnumber in (SELECT CASE rownumber WHEN '18e' then columnnumber  ELSE '13' END)");
			else
				sql.Replace("$COL$","");
			
		return sql.ToString();
		} 


		
		//get row 19 to 28 region data when oncymonth not greater than cymonth
		private string Get19bresum(string re, string cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select sumcell, rownumber, forcymonth, columnnumber from 
				(select fc1.formcellid, sumcell, fc2.rownumber, fc2.columnnumber, fc1.forcymonth
				from (select re.formcellid, sum(re.cellvalue) sumcell, re.forcymonth from
				(select Formcellid, cellvalue, ts2.forcymonth from (
				select qq1.submissionid,qq1.forcymonth, qq1.agencyid from tsubmission798 qq1,( 
				select as1.agencyid, max(as1.revision) maxrevision, as2.forcymonth from tsubmission798 as1 inner join (
				select al1.agencyid,al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo 
				from tsubmission798 al1 inner join 
				(select forcymonth, agencyid from Tsubmission798 where agencyid in (select TA.AgencyId from (SELECT AGENCYID FROM 
				TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
				) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID WHERE R.REGIONID = $RE$	)  and statusid = 'p' and forcymonth 
				between $SM$ and $CM$)as al2 on al1.agencyid=al2.agencyid and
				al1.forcymonth= al2.forcymonth and al1.statusid ='p'
				group by al1.agencyid, al2.forcymonth) as as2 on
				as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
				as1.statusid ='p' and as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				group by as1.agencyid , as2.forcymonth) qq2 where qq1.agencyid = qq2.agencyid and 
				qq1.revision = qq2.maxrevision and qq1.forcymonth = qq2.forcymonth and qq1.statusid ='p'
				) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid )re  group by re.formcellid, re.forcymonth
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid
				) ds where rownumber between '18e' and '28' $COL$  order by rownumber, forcymonth desc
				"); 
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$RE$", re); 
			
			//Mamara CER1617: new form version 200809
			if(Convert.ToInt32(cyMonth)>=200910)
				sql.Replace("$COL$"," and columnnumber in (SELECT CASE rownumber WHEN '18e' then columnnumber  ELSE '13' END)");
			else
				sql.Replace("$COL$","");
		


			return sql.ToString();
		} 



		
		//get row 19 to 28 us total when oncymonth not greater than cymonth
		private string Get19bussum(string cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select sumcell, rownumber, forcymonth, columnnumber from 
				(select fc1.formcellid, sumcell, fc2.rownumber, fc2.columnnumber, fc1.forcymonth
				from (select re.formcellid, sum(re.cellvalue) sumcell, re.forcymonth from
				(select Formcellid, cellvalue, ts2.forcymonth from (
				select qq1.submissionid,qq1.forcymonth, qq1.agencyid from tsubmission798 qq1,( 
				select as1.agencyid, max(as1.revision) maxrevision, as2.forcymonth from tsubmission798 as1 inner join (
				select al1.agencyid,al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo 
				from tsubmission798 al1 inner join 
				(select forcymonth, agencyid from Tsubmission798 where agencyid in (select AGENCYID FROM 
				TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd)  and statusid = 'p' and forcymonth 
				between $SM$ and $CM$)as al2 on al1.agencyid=al2.agencyid and
				al1.forcymonth= al2.forcymonth and al1.statusid ='p' 
				group by al1.agencyid, al2.forcymonth) as as2 on as1.agencyid = as2.agencyid and
				as1.forcymonth =as2.forcymonth and as1.statusid ='p' and 
				as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				group by as1.agencyid , as2.forcymonth) qq2 where qq1.agencyid = qq2.agencyid and 
				qq1.revision = qq2.maxrevision and qq1.forcymonth = qq2.forcymonth
				and qq1.statusid ='p' 
				) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid )re  group by re.formcellid, re.forcymonth
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid
				) ds where rownumber between '18e' and '28' $COL$ order by rownumber, forcymonth desc
			"); 
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$SM$", pismonth.ToString());
			
			//MAmara CER1617: new form version 200809
			if(Convert.ToInt32(cyMonth)>=200910)
				sql.Replace("$COL$"," and columnnumber in (SELECT CASE rownumber WHEN '18e' then columnnumber  ELSE '13' END)");
			else
				sql.Replace("$COL$","");

			return sql.ToString();
		} 

		

		
		//get row 19 to 28 data when oncymonth greater than cymonth
		private string Get29b(string locationId, string cyMonth, string onMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select max(cellvalue) cellvalue, rownumber, oncymonth, columnnumber from 
				(select fc1.formcellid, fc1.cellvalue, fc2.rownumber, fc2.columnnumber, fc1.oncymonth
				from (select Formcellid, cellvalue, ts2.oncymonth from 
				(select as1.submissionid, as1.oncymonth from tsubmission798 as1,
				(select vi1.agencyid, vi2.oncymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
				(select al1.agencyid,al2.oncymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
				( select oncymonth,agencyid from Tsubmission798  
				where agencyid = '$AGENCYID$' and forcymonth = $CM$ and oncymonth between $SM$ and $OM$ and statusid = 'p'
				) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= $CM$ and
				al1.statusid ='p' and al1.oncymonth = al2.oncymonth group by al1.agencyid, al2.oncymonth)vi2 
				where vi1.agencyid = vi2.agencyid and vi1.forcymonth = $CM$ and 
				vi1.oncymonth=vi2.oncymonth and 
				vi1.statusid ='p' and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
				group by vi1.agencyid, vi2.oncymonth,vi2.clo )as2 where 
				as1.agencyid = as2.agencyid and as1.forcymonth = $CM$ and
				as1.oncymonth =as2.oncymonth and as1.statusid = 'p' and
				as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
				and as1.revision = as2.maxrevision ) ts2, tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid 											 ) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid
				) ds where rownumber between '18e' and '28'  $COL$ group by rownumber, oncymonth, columnnumber order by rownumber, oncymonth desc
			"); 
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$SM$", pismonth2.ToString());
			sql.Replace("$OM$", onMonth);
			sql.Replace("$AGENCYID$", locationId); 

			//Mamara CER1617: new form version 200809
			if(Convert.ToInt32(cyMonth)>=200910)
				sql.Replace("$COL$"," and columnnumber in (SELECT CASE rownumber WHEN '18e' then columnnumber  ELSE '13' END)");
			else
				sql.Replace("$COL$","");
			
			return sql.ToString();
		} 

		
		//get row 1 to 18 region total
		private string GetTotal(string regionId, int cyMonth) 
		{
			
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.sumcell, fc2.rownumber, fc2.columnnumber 
					from(SELECT re.formcellid, sum(re.cellvalue) sumcell 
					from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
					(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
					(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
					(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
					(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in (select TA.AgencyId from (SELECT AGENCYID FROM 
					TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
					INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID WHERE R.REGIONID = $RR$	) 
					and statusid ='p' and forcymonth 
					between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and fc1.agencyid = fc2.agencyid and 
					fc2.statusid = 'p' group by fc2.agencyid, fc1.forcymonth
					) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
					al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
					where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
					vi1.oncymonth=vi2.maxoncymonth and  vi1.statusid = 'p' and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
					group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
					)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
					as1.oncymonth =as2.maxoncymonth and as1.statusid ='p' and 
					as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
					and as1.revision = as2.maxrevision ) ts2, tsubmissiondata798 ts1 
					where ts2.submissionid=ts1.submissionid )RE group by RE.formcellid 
					) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid	
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$RR$", regionId); 
			
			return sql.ToString();
		} 

		//CER 1676
		//get row 19 to 28 region total
		private string GetTotal19(string regionId, int cyMonth) 
		{
			
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.sumcell, fc2.rownumber, fc2.columnnumber 
					from(SELECT re.formcellid, sum(re.cellvalue) sumcell 
					from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
					(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
					(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
					(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
					(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in (select TA.AgencyId from (SELECT AGENCYID FROM 
					TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
					INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID WHERE R.REGIONID = $RR$	) 
					and statusid ='p' and forcymonth 
					between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and fc1.agencyid = fc2.agencyid and 
					fc2.statusid = 'p' group by fc2.agencyid, fc1.forcymonth
					) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
					al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
					where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
					vi1.oncymonth=vi2.maxoncymonth and  vi1.statusid = 'p' and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
					group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
					)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
					as1.oncymonth =as2.maxoncymonth and as1.statusid ='p' and 
					as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
					and as1.revision = as2.maxrevision ) ts2, tsubmissiondata798 ts1 
					where ts2.submissionid=ts1.submissionid )RE group by RE.formcellid 
					) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid	AND fc2.rownumber BETWEEN '19' AND '28'
				"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			sql.Replace("$RR$", regionId); 
			
			return sql.ToString();
		} 

		//get row 1 to 18 data us total
		private string GetUSTotal(int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.sumcell, fc2.rownumber, fc2.columnnumber 
					from(SELECT re.formcellid, sum(re.cellvalue) sumcell 
					from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
					(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
					(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
					(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
					(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in 
					(select AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					)  and statusid ='p' and forcymonth between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and 
					fc1.agencyid = fc2.agencyid and fc2.statusid ='p' group by fc2.agencyid, fc1.forcymonth 
					) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
					al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
					where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
					vi1.statusid ='p' and vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
					group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
					)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
					as1.oncymonth =as2.maxoncymonth and as1.statusid ='p' and 
					as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
					and as1.revision = as2.maxrevision ) ts2, tsubmissiondata798 ts1 
					where ts2.submissionid=ts1.submissionid )RE group by RE.formcellid 
					) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid	
			"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			
			return sql.ToString();
		} 
		
		//CER 1676
		//get row 19 to 28 data us total
		private string GetUSTotal19(int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc1.formcellid, fc1.sumcell, fc2.rownumber, fc2.columnnumber 
					from(SELECT re.formcellid, sum(re.cellvalue) sumcell 
					from (select Formcellid, cellvalue from (select as1.submissionid from tsubmission798 as1,
					(select vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo, max(vi1.revision) maxrevision from tsubmission798 vi1,  
					(select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join 
					(select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, 
					(select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in 
					(select AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '798' AND $CM$ BETWEEN CYMonthStart AND CYMonthEnd
					)  and statusid ='p' and forcymonth between $SM$ and $CM$ group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth and 
					fc1.agencyid = fc2.agencyid and fc2.statusid ='p' group by fc2.agencyid, fc1.forcymonth 
					) as al2 on al1.agencyid=al2.agencyid and al1.forcymonth= al2.forcymonth and
					al1.statusid ='p' and al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth)vi2 
					where vi1.agencyid = vi2.agencyid and vi2.forcymonth=vi1.forcymonth and 
					vi1.statusid ='p' and vi1.oncymonth=vi2.maxoncymonth and vi1.submissiontypeid = (case vi2.clo when 1 then 'initial' else 'close' end)
					group by vi1.agencyid, vi2.maxoncymonth,vi2.forcymonth,vi2.clo
					)as2 where as1.agencyid = as2.agencyid and as1.forcymonth =as2.forcymonth and
					as1.oncymonth =as2.maxoncymonth and as1.statusid ='p' and 
					as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end)
					and as1.revision = as2.maxrevision ) ts2, tsubmissiondata798 ts1 
					where ts2.submissionid=ts1.submissionid )RE group by RE.formcellid 
					) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid	AND fc2.rownumber BETWEEN '19' AND '28'
			"); 
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			
			return sql.ToString();
		} 




		//get agency list for each state
		private string GetAgencyList(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT R.REGIONID,R.Name, ST.ShortName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '798' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				WHERE $LOCATION$	
				ORDER BY R.REGIONID, TA.AgencyId, ST.Name "); 		

			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","R.REGIONID = " + locationId.ToString()); 
			return sql.ToString();  
		} 
	

		//get state list for region
		private string GetStateList(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT R.REGIONID,R.Name, ST.ShortName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '798' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				
				WHERE $LOCATION$	
				ORDER BY R.REGIONID, TA.AgencyId, ST.Name "); 		

			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","R.REGIONID = " + locationId.ToString()); 
			return sql.ToString();   
		} 
		

		//get print string for oncymonth
		private string getOnMonth(string Max_OnCYMonth) 
		{
			int onCYMonth = Convert.ToInt32(Max_OnCYMonth==""?"0":Max_OnCYMonth);
			int n = onCYMonth % 100;
			int year = onCYMonth/100;
			return (new DateTime(1900,n,1)).ToString("MMMM").ToUpper() + " " + year.ToString();
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			if(cm > 9999)
				pfy = lookup.GetFiscalYear(cm);
			else
				pfy = cm;
			int pfym = lookup.GetCYMonth(cm, -12);
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfy.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfy-1, pfym};
			cyMonth = cm;
			if(cm < 9999)
			{
				int cmm = Convert.ToInt32(cm.ToString() + "09");
				int cutoff = Convert.ToInt32(lookup.GetReportCutOffTime("SNAR121", NdbConstant.DB_ANALYSIS).ToString());
				//int cutoffYear = Convert.ToInt32(cutoff.ToString().Substring(0,4));
				//int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				//int cutoffcm = lookup.GetCYMonth(cutoff, 2);
				if(cmm > cutoff)
					cyMonth = cutoff;
				else 
					cyMonth = cmm;				
			}

		}

		

		protected override void GetLocationList() 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}

	}
}
