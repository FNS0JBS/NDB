#region Description
///#######################################################################
///#
///# Features:     Display info indirectly, on both directions.
///# Description: Originally for FSP to SNAP naming change. Before this  
///#			  utility is used, the ProgramID is shown on NDB UI 
///#			  whereever needed. For example: FSP.EBTO1.EB should be
///#			  shown on UI for new info: SNAP-EBTO1-EB.
///# Methods:     There are several methods for implement those features.
///#			  1. LoadMappingData(string Category): Load mapping data
///#				 from underlying database table: TDisplay, in which
///#				 all the mapping relations are defined. When Category
///#				 is specified, just load records for the specifing 
///#				 category on the data, while Category is not given, 
///#				 or it is blank, load all record for the table.			
///#	          2. SwitchDisplay(string ConvertingInfo, int Flag, 
///#							   string Category):
///#			     By giving the ConvertInfo, Falg and Category, 
///#				 this utility  could get Display(TDisplay field) 
///#				 by Id, or vice verse, by checking Flag value is 0 or 1.
///#			  3. ReLoadByCategory(string Category): If the current 
///#			     loading data category does not meet current need,
///#				 call this method by giving the Category value 
///#			     could reload mapping data for current uses.	
///#			  4. GetCurrentCategory(): By calling this method, users
///#				 could get which cetogory is being used(loaded).	
///#			  5. UpdateDataSet(DataSet SourceDataSet, string UpdateField, 
///#				               int Flag, string Category):
///#				 Update specific dataset and switch display for 
///#			     ProgramId/Display based on Flag/Category specified.  	
///# Created By:  Xiuping Xu
///# Modified By: Xiuping Xu
///# Create Date: 10/20/2008
///# Update Date: 11/10/2008
///# Version:     0.9
///# Further:     When set Category on SwitchDisplay in "" and "All", they
///#			  should get different functionality. If it is "", then
///#			  it DOES NOT replace substring, say FSP.FSPO1.FS to 
///#			  SNAP.FSPO1.FS, only FSP to SNAP, because there is record
///#			  on TDisplay FSP to SNAP. But if it is "All" for Category,
///#			  it should replace everywhere in the converting string to
///#			  new string based on the records on TDisplay. So FSP will be
///#			  converted to SNAP and FSP.FSPO1.FS to SNAP.FSPO1.FS if have
///#			  need to do so!				
///#			  This feature is NOT implement in Version 0.9! 		
///#
///#######################################################################
#endregion

using System;
using System.Text;
using System.Collections;
using System.Data.SqlClient;
using System.Configuration;
using System.Data;

namespace Ndb8.Business
{
    public class ConvertDisplay 
    {
        static int CurrentMaxPairIndex = 0;
        static string[,] NamePaires; 
		static string CurrentCategory = "";

        public static void LoadMappingData(string Category)
        {
			Category = Category.Trim();
			CurrentCategory = Category;

			using(SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
            {
                string strWhereClause= "";
                int i = 0;
                SqlCommand cmd = new SqlCommand();

				try
				{
					cn.Open();

					if (Category != "")
						strWhereClause = "Where Category = '" + Category + "'";

					cmd.CommandText = @"Select Count(*) As MaxRecords From TDisplay " + strWhereClause.ToString().Trim() + "; " +
						"Select [Id], [Display], [Category] From TDisplay " + strWhereClause.ToString().Trim() + " Order By [Category]";
					cmd.Connection = cn;

					SqlDataReader dr = cmd.ExecuteReader();

					do
					{
						while (dr.Read())
						{
							if (CurrentMaxPairIndex == 0)
							{
								CurrentMaxPairIndex = dr.GetInt32(0);
								NamePaires = new string[CurrentMaxPairIndex, 3];
							}
							else
							{
								NamePaires[i, 0] = dr["Id"].ToString();
								NamePaires[i, 1] = dr["Display"].ToString();
								NamePaires[i++, 2]= dr["Category"].ToString();
							}
						}
					}
					while (dr.NextResult());
					dr.Close();
				}
				catch
				{
				}
            }
        }

        //Convert between strings, if Flag = 0: Id->Display, Flag = 1: Display->Id, for Category specified
		public static string SwitchDisplay(string ConvertingInfo, int Flag, string Category)
        {
			//if not get loaded, load data from TDisplay
			if (CurrentMaxPairIndex == 0)
			{
				LoadMappingData("");
				CurrentCategory = "";
			}

            string ReturnInfo = ConvertingInfo;

			if (Flag == 0)	//Id to Display
			{
				for (int i = 0; i < CurrentMaxPairIndex; i++)
					if (Category.Trim().Length > 0)
					{
						if ((NamePaires[i, 2].Trim() == Category.Trim()) && (ConvertingInfo.IndexOf(NamePaires[i, 0]) >= 0))
						{
							ReturnInfo = ConvertingInfo.Replace(NamePaires[i, 0], NamePaires[i, 1]);
							break;
						}
					}
					else
					{
						if (ConvertingInfo.IndexOf(NamePaires[i, 0]) >= 0)
						{
							if (ConvertingInfo.Trim() == NamePaires[i, 0])
							{
								ReturnInfo = ConvertingInfo.Replace(NamePaires[i, 0], NamePaires[i, 1]);
								break;
							}
						}
					}
			}
			else	//Display to Id
			{
				for (int i = 0; i < CurrentMaxPairIndex; i++)
					if (Category.Trim().Length > 0)
					{
						if ((NamePaires[i, 2].Trim() == Category.Trim()) && (ConvertingInfo.IndexOf(NamePaires[i, 1]) >= 0))
						{
							ReturnInfo = ConvertingInfo.Replace(NamePaires[i, 1], NamePaires[i, 0]);
							break;
						}
					}
					else
					{
						if (ConvertingInfo.IndexOf(NamePaires[i, 1]) >= 0)
						{
							if (ConvertingInfo.Trim() == NamePaires[i, 1])
							{
								ReturnInfo = ConvertingInfo.Replace(NamePaires[i, 1], NamePaires[i, 0]);
								break;
							}
						}
					}
			}

            return ReturnInfo;
        }

		//if the preload category is not meeting current need, reload it by category
		public static void ReLoadByCategory(string Category)
		{
			CurrentCategory = Category;
			LoadMappingData(Category);
		}

		public static string GetCurrentCategory()
		{
			return CurrentCategory;
		}

		public static DataSet UpdateDataSet(DataSet SourceDataSet, string UpdateField, int Flag, string Category)
		{
			for (int i = 0; i < SourceDataSet.Tables[0].Rows.Count; i++)
			{
				if (Flag == 0)
					SourceDataSet.Tables[0].Rows[i][UpdateField] = SwitchDisplay(SourceDataSet.Tables[0].Rows[i][UpdateField].ToString(), 0, Category);
				else
					SourceDataSet.Tables[0].Rows[i][UpdateField] = SwitchDisplay(SourceDataSet.Tables[0].Rows[i][UpdateField].ToString(), 1, Category);
			}

			return SourceDataSet;
		}

		public static DataView UpdateDataSetView(DataSet SourceDataSet, string UpdateField, int Flag, string Category)
		{
			for (int i = 0; i < SourceDataSet.Tables[0].Rows.Count; i++)
			{
				if (Flag == 0)
					SourceDataSet.Tables[0].Rows[i][UpdateField] = SwitchDisplay(SourceDataSet.Tables[0].Rows[i][UpdateField].ToString(), 0, Category);
				else
					SourceDataSet.Tables[0].Rows[i][UpdateField] = SwitchDisplay(SourceDataSet.Tables[0].Rows[i][UpdateField].ToString(), 1, Category);
			}

			DataView dv = SourceDataSet.Tables[0].DefaultView;
			dv.Sort = UpdateField;

			return dv;
		}
    }
}
