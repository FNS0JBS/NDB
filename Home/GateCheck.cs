using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;
using Ndb8.DataAccess;

namespace Ndb8.Home
{
	/// <summary>
	/// Summary description for GateCheck.
	/// </summary>
	public class GateCheck : DAO
	{
		
		public GateCheck()
		{}

		public DataSet GetGateStatus()
		{
			
		string sql = @"
		SELECT FormId,IsClosed,IsSelectable
		FROM TGate
			";
		return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		
		public DataSet GetGateDate()
		{
				string sql = @"
		SELECT MAX(UpdateDateTime)
		FROM TGate
			";
		return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}


		public int GetFlag()
		{
			int flag = 1;
			DataSet ds;
			ds =this.GetGateStatus();
			foreach (DataRow dr1 in ds.Tables[0].Rows) 
			{ 
				//Debug.WriteLine("dr1[0]="+dr1[0].ToString()+" dr1[1]="+dr1[1].ToString());

				//if((dr1[0].ToString().Equals("M60"))|| (dr1[0].ToString().Equals("M59"))|| (dr1[0].ToString().Equals("BLOK"))|| (dr1[0].ToString().Equals("BUDGET"))|| (dr1[0].ToString().Equals("CENSUS"))|| (dr1[0].ToString().Equals("USONLY"))|| (dr1[0].ToString().Equals("PCIMS")))
				if(dr1[2].ToString().Equals("False"))
				{}
				
				else																																												

					if(dr1[1].ToString().Equals("False"))
				{flag = 0;}
			}
		return flag;
		
		}


		public string GetDate()
		{
			DataSet ds2;
			ds2=this.GetGateDate();
			DataTable dt = ds2.Tables[0];
			DataRow dr2 = dt.Rows[0];
			string date = dr2[0].ToString();
			//date= date.Substring(0,10);
			//Debug.WriteLine(date);
            DateTime date2 = DateTime.Parse(date);
            date = date2.ToShortDateString();
			return date;		
		}

	}
}
