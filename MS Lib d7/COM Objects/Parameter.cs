using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MS_Lib_d7.COM_Objects
{
    public class Parameter
    {
        public Parameter(dynamic obj) => Init(obj);

        public string Comment { get; set; }
        public string Name { get; set; }
        public string Value { get; set; }
        public string ValueComment { get; set; }

        public void Init(dynamic obj)
        {
            this.Comment = obj.Comment;
            this.Name = obj.Name;
            this.Value = obj.Value;
            this.ValueComment = obj.ValueComment;
        }
    }
}
