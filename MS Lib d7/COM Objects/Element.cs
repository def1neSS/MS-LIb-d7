using Microsoft.VisualBasic;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace MS_Lib_d7.COM_Objects
{
    public class Element
    {
        public Element(dynamic obj) => Init(obj);

        public string Description { get; set; }
        public int ElementId { get; set; }
        public bool HasParent { get; set; }
        public bool IsValid { get; set; }
        public string Name { get; set; }
        public string ObjectId { get; set; }
        public Parameters Parameters { get; set; }
        public Element Parent { get; set; }
        public Elements PathFromRoot { get; set; }
        public Element Root { get; set; }
        public Elements SubElements { get; set; }
        public Elements SubElementsALL { get; set; }
        public Func<string, Elements> AddChild { get; set; }
        public Action<Element> CopyFrom { get; set; }
        public Func<int, Element> GetById { get; set; }
        public Func<int, Element> GetParentbyLevel { get; set; }
        public Func<string, string> GetPath { get; set; }
        public Func<string, string> GetValue { get; set; }
        public Func<string, string> GetValueComment { get; set; }

        private void Init(dynamic obj)
        {
            Description = obj?.ToString() ?? "";
            //
            //......
        }
    }
}
