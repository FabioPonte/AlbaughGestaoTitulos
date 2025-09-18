
//using System;
//using System.Collections.Generic;
//using System.Linq;
//using System.Text;
//using System.Threading.Tasks;

//namespace Addon.AlbaughAgro.BaixaTitulos.Models
//{
//    public class JournalEntryModel
//    {
//        public string ReferenceDate { get; set; }
//        public string DueDate { get; set; }
//        public string TaxDate { get; set; }
//        public string Memo { get; set; }
//        public string Reference { get; set; }
//        public string Reference2 { get; set; }
//        public string Reference3 { get; set; }
//        public List<JournalEntryLineModel> JournalEntryLines { get; set; }

//        public class JournalEntryLineModel
//        {
//            public string BPLID { get; set; }
//            public string AccountCode { get; set; }
//            public string ShortName { get; set; }
//            public string Debit { get; set; }
//            public string Credit { get; set; }
//            public string CostingCode { get; set; }
//            public string LineMemo { get; set; }
//            //public string ReferenceDate1 { get; set; }
//            public string DueDate { get; set; }
//            public string TaxDate { get; set; }
//            public string CostingCode2 { get; set; }
//            public string CostingCode3 { get; set; }
//            public string CostingCode4 { get; set; }
//        }

//        public JournalEntryModel()
//        {
//            JournalEntryLines = new List<JournalEntryLineModel>();
//        }
//    }

//    public class JournalVoucherModel
//    {
//        public JournalEntryModel JournalEntry { get; set; }

//        public JournalVoucherModel()
//        {
//            JournalEntry = new JournalEntryModel();
//        }
//    }

//    public class JournalVoucherServiceModel
//    {
//        public JournalVoucherModel JournalVoucher { get; set; }

//        public JournalVoucherServiceModel()
//        {
//            JournalVoucher = new JournalVoucherModel();
//        }
//    }

//}
