using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
	/// <summary>
    /// Description: SNAP Monthly FNS-388/FNS-46 Statewide Summary Report FY10+ (SNAP-KD-1P) – Analysis Data
    /// Created By:  Xiuping
    /// Created On:  01/27/2012
    /// Created For: CR 1872
	/// </summary>
    
    public class NdbSNAPKD1A : NdbSNAPKD1P 
    {
        public NdbSNAPKD1A() 
        {
			_ratio = 0.1;
            this.isAnalysis = true;
        }
    }
}
