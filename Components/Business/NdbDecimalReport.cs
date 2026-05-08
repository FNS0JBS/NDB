using System;
using System.Data;
using System.Data.SqlClient;
using System.Collections;


using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbDecimalReport.
	/// </summary>
	public abstract class NdbDecimalReport: NdbReport{


		protected const int elementColStart = 2;
		protected const int elementRowStart = 5;
		protected const int maxCol = 100;
		protected const int maxRow = 200;

		protected Hashtable specialFormatElements = new Hashtable();

		public NdbDecimalReport(){
			getSpecialFormatElements();
		}

		private void getSpecialFormatElements(){
		
			string sqlDecimalElements = @" SELECT ElementId, FormatString FROM TElementFormat ";
			//string sqlDecimalElements = @"SELECT ElementId FROM TElement WHERE ElementId IN ('30006','30005','30004' )";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlDecimalElements)) {
				while (reader.Read()) {
					//specialFormatElements.Add(reader["ElementId"].ToString(), "#,##0.00" );
					specialFormatElements.Add(reader["ElementId"].ToString(), reader["FormatString"].ToString());
				}
			reader.Close();
			}
		}

		public void formatDecimalColumn(int columnIndex, SAWorksheet sheet, string formatString){
			for (int i = elementRowStart; i<=maxRow; i++)
				sheet.Cells[i, columnIndex].Format.Number = formatString;
		}

		public void formatWholePage( int columnEnd, SAWorksheet sheet, string formatString){
			for ( int i = elementRowStart; i <= maxRow; i++)
				for ( int j = elementColStart; j <= columnEnd; j++)
					sheet.Cells[i,j].Format.Number = formatString;
		}

		public void formatDecimalElements(){
			if (this.ElementList == null)
				return;

			string[] elements = this.ElementList.Split(new Char[]{','});
			for ( int i =0; i<elements.Length -1; i++){
				string elementString = elements[i];
				if (elementString.IndexOf(":")>0)
					elementString = elementString.Substring(0, elementString.IndexOf(":"));
				if (specialFormatElements.ContainsKey(elementString))
					formatElementCol(i,specialFormatElements[elementString].ToString());
			}
		}


		abstract protected void formatElementCol(int elementIndex, string formatString);

	}
}
