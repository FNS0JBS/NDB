/*
 * SNAR004R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR004R1.cs 2     6/05/13 4:02p Jshi $
 * RACIAL HOUSEHOLD PARTICIPATION ON INDIAN RESERVATIONS - FNS-101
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

	public class NdbSNAR004R1: NdbReport 
	{
		protected int cyMonth;	//store selected time
		protected string cy;	//store selected time
		protected int sheetNumber;
		protected string locationId;	//code from menu
		bool all =false;		//selected ALL
		bool ndata =false;		//no data for selected criteria
		DataTable tablepage, tabledata, tablere, tableus;
		protected string re;	//region name
		protected string res = "";	//region shortname
		decimal [] A = new decimal[6];	//store sum of each colum for one state
		int p;
				
		SAWorksheet sheet;
		private string[] reName = {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO","DOD"};
		private string[] regionName = {"NORTHEAST", "MID-ATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN PLAINS","WESTERN","DOD"};
		string con = NdbConfiguration.ConnectionString;
			
		
		public NdbSNAR004R1() 
		{
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR004R1.xlsx",false);
			locationId = LocationIn.Replace(",","");
			
			if("X".Equals(locationId))	//selected all
				all= true;
			
			if(all)	
			{
				for (int i = -8; i<= -2; i++) 
					PutData(xlApp,i.ToString(), cyMonth);	//each region
				PutData(xlApp,"0",cyMonth);					//US total
			}
			else							//region and state
			{
				PutData(xlApp,locationId, cyMonth);
				PutData(xlApp,"0",cyMonth);
			}
			return xlApp;
		}

		
		private void PutData(SAExcelApplication xl, string locationId, int cyMonth) 
		{
			
			if (Convert.ToInt32(locationId)== 0)	//US total
			{
				if(ndata)	//no agency for region or state
					return;

				DataSet dsusdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetUSData(cyMonth));	//region and US total data 
				tableus = dsusdata.Tables[0];
				int nRowus = tableus.Rows.Count;
				res ="US";
				sheet= createOneSheet();
				sheet.Cells[2 ,1].Value = "NATIONAL TOTAL";
				sheet.Cells[9 ,1].Value = "NATIONAL TOTAL";

				if (nRowus==0)	//all US no data
				{
					//sheet.Cells[9 ,1].Value = "No data found for the selected criteria";
					sheet.Cells[9,3].Value = 0;	//for fix bug
					sheet.Cells[9,4].Value = 0;
					sheet.Cells[9,5].Value = 0;
					sheet.Cells[9,6].Value = 0;
					sheet.Cells[9,7].Value = 0;
					return;
				}

				DataView dv = tableus.DefaultView;
						
				foreach (DataRowView row in dv)
				{
					string col = row[0].ToString();
					decimal cellvalue = Convert.ToDecimal(row[1]);
				
					if(col.Equals("1"))
						sheet.Cells[9,3].Value = cellvalue;
					if(col.Equals("2"))
						sheet.Cells[9,4].Value = cellvalue;
					if(col.Equals("3"))
						sheet.Cells[9,5].Value = cellvalue;
					if(col.Equals("4"))
						sheet.Cells[9,6].Value = cellvalue;
					if(col.Equals("5"))
						sheet.Cells[9,7].Value = cellvalue;
				}

				decimal asum=0;	//sum of each colum
				for(int j=3; j < 8; j++)
					asum =asum + Convert.ToDecimal(sheet.Cells[9,j].Value);
						
				sheet.Cells[9,8].Value = asum;

				if(Convert.ToDecimal(sheet.Cells[9,8].Value)!=0)	//percentage
				{
					sheet.Cells[10, 3].Value = Convert.ToDecimal(sheet.Cells[9,3].Value)/Convert.ToDecimal(sheet.Cells[9,8].Value);
					sheet.Cells[10, 4].Value = Convert.ToDecimal(sheet.Cells[9,4].Value)/Convert.ToDecimal(sheet.Cells[9,8].Value);
					sheet.Cells[10, 5].Value = Convert.ToDecimal(sheet.Cells[9,5].Value)/Convert.ToDecimal(sheet.Cells[9,8].Value);
					sheet.Cells[10, 6].Value = Convert.ToDecimal(sheet.Cells[9,6].Value)/Convert.ToDecimal(sheet.Cells[9,8].Value);
					sheet.Cells[10, 7].Value = Convert.ToDecimal(sheet.Cells[9,7].Value)/Convert.ToDecimal(sheet.Cells[9,8].Value);
				}
			}	//end for US total
			else
			{

				p = 1;
				DataSet dspage = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPage(locationId,cyMonth));	//layout data 
				tablepage = dspage.Tables[0];	
				int nRowCount = tablepage.Rows.Count;
				if (nRowCount==0)
				{
					if(!all)
					{
						DataSet ReIdDS = SqlAccess.ExecuteDataset(con, CommandType.Text, ReId(locationId)); //for fix bug
						locationId = (string) ReIdDS.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();	//get regionid
						re = regionName[8+ Convert.ToInt32(locationId)];
						res = reName[8+ Convert.ToInt32(locationId)];
						sheet= createOneSheet();
						sheet.Cells[2 ,1].Value = "REGION: " + re;
						sheet.Cells[8 ,1].Value = "No data found for the selected criteria";
						ndata =true;
					}
					return;
				}

				DataSet dsdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(locationId,cyMonth));	//get data
		
				if (Convert.ToInt32(locationId)> 0)
					locationId = (string) tablepage.Rows[0].ItemArray.GetValue(0).ToString();	//get regionid
				DataSet dsredata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReData(locationId,cyMonth));	//region total data 
				
				re = regionName[8+ Convert.ToInt32(locationId)];
				res = reName[8+ Convert.ToInt32(locationId)];
				
				tabledata = dsdata.Tables[0];
				int nRow = tabledata.Rows.Count;	
				tablere = dsredata.Tables[0];
				int nRowRe = tablere.Rows.Count;		
				int rw = 0;	//row adjust value
				
				sheet= createOneSheet();
				int lstateId = Convert.ToInt32(tablepage.Rows[0].ItemArray.GetValue(2));	//last stateid
				string staten = tablepage.Rows[0].ItemArray.GetValue(1).ToString();
				sheet.Cells[8 ,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper(staten);	//uppercase
				sheet.Cells[2 ,1].Value = "REGION: " + re;
				
				sheet.Cells[9 ,1].Value = "  " + tablepage.Rows[0].ItemArray.GetValue(4);	//first agency
				sheet.Cells[9,2].Value = tablepage.Rows[0].ItemArray.GetValue(3);
				
				for(int index = 0; index < nRowCount; index++)	//loop for each state or region agency name
				{
					int stateId = Convert.ToInt32(tablepage.Rows[index].ItemArray.GetValue(2)); 
					if(lstateId !=stateId)	//if different go to next state
					{
						drawdash(sheet, rw);	//draw dash for state total
						
						sheet.Cells[9 + rw ,2].Value="TOTAL";
						sheet.Cells[9 + rw ,3].Value=A[1];	//state total value
						sheet.Cells[9 + rw ,4].Value=A[2];
						sheet.Cells[9 + rw ,5].Value=A[3];
						sheet.Cells[9 + rw ,6].Value=A[4];
						sheet.Cells[9 + rw ,7].Value=A[5];
						sheet.Cells[9 + rw ,8].Value=A[0];

						if(Convert.ToDecimal(sheet.Cells[9+rw,8].Value)!=0)
						{
							sheet.Cells[10+rw, 3].Value = Convert.ToDecimal(sheet.Cells[9+rw,3].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 4].Value = Convert.ToDecimal(sheet.Cells[9+rw,4].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 5].Value = Convert.ToDecimal(sheet.Cells[9+rw,5].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 6].Value = Convert.ToDecimal(sheet.Cells[9+rw,6].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 7].Value = Convert.ToDecimal(sheet.Cells[9+rw,7].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						}
						
						for(int k=0; k<6; k++)	//reset 
							A[k]=0;
						
						rw = rw + 4;	//adjust to next state
						
						if(rw > 40)		//jump to next page
						{
							sheet= createOneSheet();
							sheet.Cells[2,1].Value = "Region: " + res;
							rw = 0;
						}
						
						sheet.Cells[8+rw,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToUpper(tablepage.Rows[index].ItemArray.GetValue(1).ToString());
						index=index-1;
						lstateId = stateId;	//reset state id
					} 
					else	//different agency
					{
						 
						sheet.Cells[9 + rw ,1].Value = "  "+ tablepage.Rows[index].ItemArray.GetValue(4);
						sheet.Cells[9 + rw ,2].Value = tablepage.Rows[index].ItemArray.GetValue(3);
						
						tabledata.DefaultView.RowFilter = "AgencyId = '" + (string) tablepage.Rows[index].ItemArray.GetValue(3) + "'";
			
						DataView dv = tabledata.DefaultView;
						
						sheet.Cells[9+rw,3].Value = 0;	//preset for each colum value
						sheet.Cells[9+rw,4].Value = 0;
						sheet.Cells[9+rw,5].Value = 0;
						sheet.Cells[9+rw,6].Value = 0;
						sheet.Cells[9+rw,7].Value = 0;
						
						foreach (DataRowView row in dv)	//loop for get data
						{
							string col = row[0].ToString();
							decimal cellvalue = Convert.ToDecimal(row[1]);
				
							if(col.Equals("1"))
							{
								A[1] = A[1] + cellvalue;
								sheet.Cells[9+rw,3].Value = cellvalue;
							}
							if(col.Equals("2"))
							{
								A[2] = A[2] + cellvalue;
								sheet.Cells[9+rw,4].Value = cellvalue;
							}
							if(col.Equals("3"))
							{
								A[3] = A[3] + cellvalue;
								sheet.Cells[9+rw,5].Value = cellvalue;
							}
							if(col.Equals("4"))
							{	
								A[4] = A[4] + cellvalue;
								sheet.Cells[9+rw,6].Value = cellvalue;
							}
							if(col.Equals("5"))
							{
								A[5] = A[5] + cellvalue;
								sheet.Cells[9+rw,7].Value = cellvalue;
							}
						 }
						
						decimal asum=0;
						for(int j=3; j < 8; j++)
							asum = asum + Convert.ToDecimal(sheet.Cells[9+rw,j].Value);
						
						sheet.Cells[9+rw,8].Value = asum;
						A[0] =A[0] + asum;

						if(Convert.ToDecimal(sheet.Cells[9+rw,8].Value)!=0)
						{
							sheet.Cells[10+rw, 3].Value = Convert.ToDecimal(sheet.Cells[9+rw,3].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 4].Value = Convert.ToDecimal(sheet.Cells[9+rw,4].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 5].Value = Convert.ToDecimal(sheet.Cells[9+rw,5].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 6].Value = Convert.ToDecimal(sheet.Cells[9+rw,6].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							sheet.Cells[10+rw, 7].Value = Convert.ToDecimal(sheet.Cells[9+rw,7].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						}
						
						rw =rw+2;	//adjust for next agency
						
						if(rw > 42)	
						{
							sheet= createOneSheet();
							sheet.Cells[2,1].Value = "Region: " + res;
							rw = 0;
						}
						
						if(index==nRowCount-1)	//last agency 
						{
							drawdash(sheet, rw);
							sheet.Cells[9 + rw ,2].Value= "TOTAL"; 
							sheet.Cells[9 + rw ,3].Value=A[1];
							sheet.Cells[9 + rw ,4].Value=A[2];
							sheet.Cells[9 + rw ,5].Value=A[3];
							sheet.Cells[9 + rw ,6].Value=A[4];
							sheet.Cells[9 + rw ,7].Value=A[5];
							sheet.Cells[9 + rw ,8].Value=A[0];

							if(Convert.ToDecimal(sheet.Cells[9+rw,8].Value)!=0)
							{
								sheet.Cells[10+rw, 3].Value = Convert.ToDecimal(sheet.Cells[9+rw,3].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
								sheet.Cells[10+rw, 4].Value = Convert.ToDecimal(sheet.Cells[9+rw,4].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
								sheet.Cells[10+rw, 5].Value = Convert.ToDecimal(sheet.Cells[9+rw,5].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
								sheet.Cells[10+rw, 6].Value = Convert.ToDecimal(sheet.Cells[9+rw,6].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
								sheet.Cells[10+rw, 7].Value = Convert.ToDecimal(sheet.Cells[9+rw,7].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
							}

							for(int k=0; k<6; k++)	//reset 
								A[k]=0;
							
						}
						
					}	//end of else
				
				}	//end of for loop
				
				rw = rw+4;	//for region total
				
				if(rw > 42)
				{
					sheet= createOneSheet();
					sheet.Cells[2,1].Value = "Region: " + res;
					rw = 0;
				}
				sheet.Cells[9 + rw ,1].Value = "REGION TOTAL";
				sheet.Cells[9+rw,3].Value = 0;
				sheet.Cells[9+rw,4].Value = 0;
				sheet.Cells[9+rw,5].Value = 0;
				sheet.Cells[9+rw,6].Value = 0;
				sheet.Cells[9+rw,7].Value = 0;

				if(nRowRe!=0)
				{
					tablere.DefaultView.RowFilter = "RegionId = '" + (string) tablere.Rows[0].ItemArray.GetValue(2).ToString() + "'";
			
					DataView dv = tablere.DefaultView;
						
					foreach (DataRowView row in dv)
					{
						string col = row[0].ToString();
						decimal cellvalue = Convert.ToDecimal(row[1]);
				
						if(col.Equals("1"))
							sheet.Cells[9+rw,3].Value = cellvalue;
						if(col.Equals("2"))
							sheet.Cells[9+rw,4].Value = cellvalue;
						if(col.Equals("3"))
							sheet.Cells[9+rw,5].Value = cellvalue;
						if(col.Equals("4"))
							sheet.Cells[9+rw,6].Value = cellvalue;
						if(col.Equals("5"))
							sheet.Cells[9+rw,7].Value = cellvalue;
					}

					decimal asum=0;
					for(int j=3; j < 8; j++)
						asum =asum + Convert.ToDecimal(sheet.Cells[9+rw,j].Value);
						
					sheet.Cells[9+rw,8].Value = asum;

					if(Convert.ToDecimal(sheet.Cells[9+rw,8].Value)!=0)
					{
						sheet.Cells[10+rw, 3].Value = Convert.ToDecimal(sheet.Cells[9+rw,3].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						sheet.Cells[10+rw, 4].Value = Convert.ToDecimal(sheet.Cells[9+rw,4].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						sheet.Cells[10+rw, 5].Value = Convert.ToDecimal(sheet.Cells[9+rw,5].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						sheet.Cells[10+rw, 6].Value = Convert.ToDecimal(sheet.Cells[9+rw,6].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
						sheet.Cells[10+rw, 7].Value = Convert.ToDecimal(sheet.Cells[9+rw,7].Value)/Convert.ToDecimal(sheet.Cells[9+rw,8].Value);
					}
				}	//end of if
			}	//end of ELSE			
		}

		//get regionid if no data
		private string ReId(string locationId)
		{
			StringBuilder sql = new StringBuilder(@" 
				select regionid from tstate where $LOCATION$");
			sql.Replace("$LOCATION$","STATEID = " + locationId);
			return sql.ToString(); 
		}
 
		//get each agency name
		private string GetPage(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				where $LOCATION$ order by ST.REGIONID,M.AGENCYID");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","ST.REGIONID = " + locationId.ToString()); 
			
			return sql.ToString(); 
		} 

		//get state or region agency data
		private string GetData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc2.columnnumber, fc1.cellvalue, fc1.regionid, fc1.state,fc1.agencyid, fc1.name from (
				select Z2.Regionid, z2.State, Z2.Stateid,Z2.Agencyid, Z2.Name, z1.formcellid, z1.cellvalue
				from tsubmissiondata101 z1, 
				(select mn.* from
				(select t1.revision,t1.submissionid, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				where $LOCATION$
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$ )MN ,
				(select max(t1.revision) revision, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				where $LOCATION$
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$
				group by regionid,state,stateid,t2.agencyid,name) MA
				where mn.revision=ma.revision and mn.regionid=ma.regionid and mn.stateid = ma.stateid
				and mn.agencyid=ma.agencyid
				) Z2 where z1.submissionid = z2.submissionid 
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				order by regionid, agencyid, columnnumber");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","ST.REGIONID = " + locationId.ToString()); 
			
			return sql.ToString(); 
		} 
		

		//get regional total datat
		private string GetReData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc2.columnnumber, fc1.cellvalue, fc1.regionid from (
				select regionid, formcellid, sum(cellvalue) cellvalue from(
				select Z2.Regionid, z2.State, Z2.Stateid,Z2.Agencyid, Z2.Name, z1.formcellid, z1.cellvalue
				from tsubmissiondata101 z1, 
				(select mn.* from
				(select t1.revision,t1.submissionid, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				where $LOCATION$
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$ )MN ,
				(select max(t1.revision) revision, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				where $LOCATION$
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$
				group by regionid,state,stateid,t2.agencyid,name) MA
				where mn.revision=ma.revision and mn.regionid=ma.regionid and mn.stateid = ma.stateid
				and mn.agencyid=ma.agencyid
				) Z2 where z1.submissionid = z2.submissionid ) sm group by regionid, formcellid
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				order by regionid, columnnumber");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","ST.REGIONID = " + locationId.ToString()); 
			
			return sql.ToString(); 
		} 
		
		//get US total datat
		private string GetUSData(int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				select fc2.columnnumber, fc1.cellvalue from (
				select formcellid, sum(cellvalue) cellvalue from(
				select Z2.Regionid, z2.State, Z2.Stateid,Z2.Agencyid, Z2.Name, z1.formcellid, z1.cellvalue
				from tsubmissiondata101 z1, 
				(select mn.* from
				(select t1.revision,t1.submissionid, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$ )MN ,
				(select max(t1.revision) revision, t2.* from tsubmission101 t1, 
				(SELECT R.REGIONID,ST.NAME STATE,ST.STATEID, TA.AgencyId, TA.NAME FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen WHERE FormId = '101' AND PROGRAMID = 'FDPIR' 
				AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				) t2 where t1.agencyid = t2.agencyid and t1.forcymonth=$CYMONTH$
				group by regionid,state,stateid,t2.agencyid,name) MA
				where mn.revision=ma.revision and mn.regionid=ma.regionid and mn.stateid = ma.stateid
				and mn.agencyid=ma.agencyid
				) Z2 where z1.submissionid = z2.submissionid ) sm group by formcellid
				) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid 
				order by columnnumber");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			return sql.ToString(); 
		} 


		//draw dash for state total
		private void drawdash(SAWorksheet sheet, int rw)
		{
			for(int i = 3; i < 9; i ++)
				sheet.Cells[8 + rw,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
			for(int i = 1; i < 9; i ++)
			sheet.Cells[10 + rw ,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDashed);
		}

	
		
		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;

			if(res.Equals("US"))
				sheet.Name = res;
			else
                sheet.Name = res + p++;

			sheet.Cells[1,8].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,8].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			
			sheet.Cells[3,3].Value = "July  " + cy.Substring(0,4);
			
			//Clear border
			for(int i = 8; i < 52; i++)
				for(int j = 1; j < 9; j++)
				sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
			
			for ( int row = 8; row <= 52; row++) 
				for ( int col = 1; col <= 8; col++) 
				{
					sheet.Cells[row, col].ClearContents();
					sheet.Cells[row, col].Format.Font.Bold = 0; 
				}
			
			
			return sheet; 
		}
	
		
		//get cyMonth
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = (string)timeIn[0] + "07";	//selected month	 
			cyMonth = Convert.ToInt32(cy);	
		}


		protected override void GetLocationList() 
		{
			//string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//this.LocationList = locationIn[0].ToString();
			//locationId = locationIn[0].ToString();
		}

	}
}
