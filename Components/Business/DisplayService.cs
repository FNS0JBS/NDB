/*
 * DisplayService
 *
 * Copyright (C) 2004, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/DisplayService.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
		
	/// <summary>
	/// Summary description for DisplayService.
	/// <CER#>2140</CER#>
	/// <ChangedBy>PMehta</ChangedBy>
	/// <Purpose>
	/// This service is created to mask program ids with new program ids as a part of 
	/// FSP to SNAP name change for Release 4.9. Currently it is used for masking program ids. But
	/// in future it can be used for masking any ids (e.g.: form id etc). 
	/// There should be two methods created for each id.
	/// (1) To get Display value based on original Id
	/// (2) To get Original Id based on Display value.
	/// Table TDisplay contains mapping value for ids. 
	/// </Purpose>
	/// <List of other components affected>
	/// The services from this class will be reffered by many components to convert Id to Display and Display to Id
	/// </List of other components affected>
	/// </summary>
	public class DisplayService : DAO
	{

		
		#region Declare

		public static Hashtable htCategoryForIdToDisplay = null;
		public static Hashtable htCategoryForDisplayToId = null;

		private const string conStrPROGRAM = "ProgramId";
		private const string conStrMAINPROGRAM = "MainProgramId";
		
		#endregion

		#region Common

		/// <summary>
		/// Summary description for LoadHashtable.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will load two main Hashtables. 
		/// (1) htCategoryForIdToDisplay used for getting Id from Dispaly value.
		/// (2) htCategoryForDisplayToId used for getting Dispaly value from Id.
		/// Each of above Hashtable contains (Child) Hashtable for each category as value 
		/// and category as key. 
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
	
		private static void LoadHashtable()
		{

			htCategoryForIdToDisplay = new Hashtable();
			htCategoryForDisplayToId = new Hashtable();
			
			string sqlCategory= @"SELECT [Category],[Id], [Display] FROM TDisplay ORDER BY [Category],[Id]";
			string strPrevCategory = "";
			Hashtable htChildForIdToDisplay = new Hashtable();
			Hashtable htChildForDisplayToId = new Hashtable();
			string strCategory,strId,strDisplay;
			
			using( SqlDataReader readerCategory = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlCategory) ) 
			{
				if(readerCategory.HasRows)
				{
					while (readerCategory.Read()) 
					{
						strCategory = readerCategory.GetString(0);
						strId = readerCategory.GetString(1);
						strDisplay = readerCategory.GetString(2);

						if(strCategory != strPrevCategory)
						{
							if(strPrevCategory != "")
							{
								htCategoryForIdToDisplay[strPrevCategory] = htChildForIdToDisplay;
								htCategoryForDisplayToId[strPrevCategory] = htChildForDisplayToId;

								htChildForIdToDisplay = new Hashtable();
								htChildForDisplayToId = new Hashtable();

							}
							
							htCategoryForIdToDisplay.Add(strCategory,null);
							htCategoryForDisplayToId.Add(strCategory,null);

							htChildForIdToDisplay.Add(strId,strDisplay);
							htChildForDisplayToId.Add(strDisplay,strId);

							strPrevCategory = strCategory;

						}
						else
						{
							htChildForIdToDisplay.Add(strId,strDisplay);
							htChildForDisplayToId.Add(strDisplay,strId);

						}

					}

					htCategoryForIdToDisplay[strPrevCategory] = htChildForIdToDisplay;
					htCategoryForDisplayToId[strPrevCategory] = htChildForDisplayToId;

				}

				readerCategory.Close();
			}
		}

		/// <summary>
		/// Summary description for getDisplay.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Display(new) value (TDisplay table )based on 
		/// Original Id for specified category.
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>

		public static string getDisplay(string category, string id)
		{
			if(htCategoryForIdToDisplay==null) { LoadHashtable();}
			
			string display;
			Hashtable htIdtoDisplay;
			if(htCategoryForIdToDisplay.ContainsKey(category))
			{
				htIdtoDisplay = (Hashtable) htCategoryForIdToDisplay[category];
				if(htIdtoDisplay.ContainsKey(id))
				{
					display = htIdtoDisplay[id].ToString();
				}
				else
				{
					display = id;
				}
			}
			else
			{
				display = id;

			}
			
			return display;
	
		}

		/// <summary>
		/// Summary description for getId.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Original Id based on 
		/// Display(new) value (TDisplay table) for specified cateogory.
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
	
		public static string getId(string category, string display)
		{
			if(htCategoryForDisplayToId==null) { LoadHashtable();}

			string id;
			Hashtable htDisplayToId;
			if(htCategoryForDisplayToId.ContainsKey(category))
			{
				htDisplayToId = (Hashtable) htCategoryForDisplayToId[category];
				if(htDisplayToId.ContainsKey(display))
				{
					id = htDisplayToId[display].ToString();
				}
				else
				{
					id = display;
				}
			}
			else
			{
				id = display;

			}
			
			return id;
	
		}

	
		/// <summary>
		/// Summary description for getDisplayDataSet.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return the DataSet for UI.		
		/// It will create a column for display if it does not exist and assigned diplay value.
		/// It will also create a column for new Desciption value based on display value and assign
		/// value based on formula = [display value] + " - " [description].
		/// Pass "displayCol" or "displayDescriptionCol" as null if any specific column do not need to be created
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
		public static DataSet getDisplayDataSet(string category, DataSet ds, string idCol, string displayCol, string descriptionCol, string displayDescriptionCol)
		{
			
			if(category == null || ds == null || idCol == null )
				return ds;

			if(displayCol != null)
			{
				if(!ds.Tables[0].Columns.Contains(displayCol))
				{
					ds.Tables[0].Columns.Add(displayCol);
				}
				foreach(System.Data.DataRow dr in ds.Tables[0].Rows)
				{
					dr[displayCol] = getDisplay(category,dr[idCol].ToString());					
				}
				
				ds.AcceptChanges();				
			}
			
			if (displayDescriptionCol !=null && descriptionCol != null)
			{
				if(!ds.Tables[0].Columns.Contains(displayDescriptionCol))
				{
					ds.Tables[0].Columns.Add(displayDescriptionCol);
				}
				
				foreach(System.Data.DataRow dr in ds.Tables[0].Rows)
				{
					dr[displayDescriptionCol] = getDisplay(category,dr[idCol].ToString()) + " - " + (dr.IsNull(descriptionCol) ? "" : dr[descriptionCol].ToString()); 
				}
				ds.AcceptChanges();
				
			}
			return ds;				
		}	

		#endregion

		#region Category=ProgramId	

		/// <summary>
		/// Summary description for getProgramDisplay.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Display(new) Program Id (TDisplay table )based on 
		/// Original Program Id (TProgram table).
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>

		public static string getProgramDisplay(string programId)
		{
			return getDisplay(conStrPROGRAM,programId);
		}

        ///<Summary>
        ///<CER>3646</CER>
        ///<ChangedBy>EWu</ChangedBy>
        ///<Purpose>Restructure About FPRS Page</Purpose>
        ///<List-of-other-components-affected>About.aspx,About.aspx.cs,FormService.cs,ProgramService.cs,DisplayService.cs,form101_v198002.xsl,form101_v199509.xsl,form101_v200610.xsl,form101_v200812.xsl</List-of-other-components-affected>
        ///</Summary>
        public static string[] getProgramArrayDisplay(string[] programId)
        {
            string[] programIdDisplay = new string[programId.Length];
            for (int i = 0; i < programId.Length; i++)
            {
                programIdDisplay[i] = getDisplay(conStrPROGRAM, programId[i]);
            }
            return programIdDisplay;
        }

        ///<Summary>
        ///<CER>3646</CER>
        ///<ChangedBy>EWu</ChangedBy>
        ///<Purpose>Restructure About FPRS Page</Purpose>
        ///<List-of-other-components-affected>About.aspx,About.aspx.cs,FormService.cs,ProgramService.cs,DisplayService.cs,form101_v198002.xsl,form101_v199509.xsl,form101_v200610.xsl,form101_v200812.xsl</List-of-other-components-affected>
        ///</Summary>
        public static string getProgramListDisplay(string programIdList)
        {
            string[] programIds = programIdList.Split(new char[] { ',' });
            string[] programIdsDisplay = getProgramArrayDisplay(programIds);
            string programIdListDisplay;
            string sep=",";
            programIdListDisplay = String.Join(sep, programIdsDisplay);

            return programIdListDisplay;
        }

		
		/// <summary>
		/// Summary description for getProgramId.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Original Program Id (TProgram table) based on 
		/// Display(new) Program Id (TDisplay table).
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
		
		public static string getProgramId(string display)
		{
			return getId(conStrPROGRAM,display);
		}


		/// <summary>
		/// Summary description for getProgramDisplayDataSet.
		/// <CER#>2140</CER#>
		/// <ChangedBy>Kevin</ChangedBy>
		/// <Purpose>
		/// This method will return the DataSet for UI with Manipulation on ProgramId and Display 
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
		public static DataSet getProgramDisplayDataSet(DataSet ds, string programIdCol, string programDisplayCol, string descriptionCol, string displayDescriptionCol)
		{
			return 	getDisplayDataSet(conStrPROGRAM, ds, programIdCol, programDisplayCol,descriptionCol,displayDescriptionCol);
		}	
	
		#endregion

		#region Category=MainProgramId

		/// <summary>
		/// Summary description for getMainProgramDisplay.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Display(new) Main Program Id (TDisplay table )based on 
		/// Original Main Program Id (TMainProgram table).
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>

		public static string getMainProgramDisplay(string mainProgramId)
		{
			return getDisplay(conStrMAINPROGRAM,mainProgramId);
	
		}

		/// <summary>
		/// Summary description for getMainProgramId.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return Original Main Program Id (TMainProgram table) based on 
		/// Display(new) Main Program Id (TDisplay table).
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
		
		public static string getMainProgramId(string display)
		{
			return getId(conStrMAINPROGRAM,display);
		}


		/// <summary>
		/// Summary description for getMainProgramDisplayDataSet.
		/// <CER#>2140</CER#>
		/// <ChangedBy>PMehta</ChangedBy>
		/// <Purpose>
		/// This method will return the DataSet for UI with Manipulation on MainProgramId and Display 
		/// </Purpose>
		/// <List of other components affected>None</List of other components affected>
		/// </summary>
		public static DataSet getMainProgramDisplayDataSet(DataSet ds, string mainProgramIdCol, string mainProgramDisplayCol, string descriptionCol, string displayDescriptionCol)
		{
			return getDisplayDataSet(conStrMAINPROGRAM,ds,mainProgramIdCol,mainProgramDisplayCol,descriptionCol,displayDescriptionCol);						
		}	
		

		#endregion



	}
}
