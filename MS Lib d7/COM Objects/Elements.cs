using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MS_Lib_d7.COM_Objects
{
    public class Elements
    {
        public Elements(dynamic obj) => Init(obj);

        public int Count { get; set; }
        public Action<object> Add { get; set; }
        public Func<object, Element> Item { get; set; }
        public Action<object> Remove { get; set; }

        public void Init(dynamic obj)
        {
            this.Count = obj.Count;
            this.Add = obj.Add;
            this.Item = obj.Item;
            this.Remove = obj.Remove;
        }
    }
}
