using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MS_Lib_d7.COM_Objects
{
    public class Parameters
    {
        public Parameters(dynamic obj) => Init(obj);

        public int Count { get; set; }
        public Action DeleteAll { get; set; }
        public Action<string> DeleteParameter { get; set; }
        public Func<object, bool> Has { get; set; }
        public Func<object, Parameter> Item { get; set; }
        public Action<string, string, object, object> SetParameter { get; set; }
        public List<Parameter> ParameterList { get; set; } = new List<Parameter>();

        public void Init(dynamic obj)
        {
            this.Count = obj.Count;
            this.DeleteAll = () => obj.DeleteAll();
            this.DeleteParameter = (name) => obj.DeleteParameter(name);

            this.Has = (key) =>
            {
                var result = obj.Has(key);
                return result is bool b ? b : Convert.ToBoolean(result);
            };

            this.Item = (key) => new Parameter(obj.Item(key));

            this.SetParameter = (name, value, comment, valueComment) =>
            {
                if (comment == null && valueComment == null)
                    obj.SetParameter(name, value);
                else if (valueComment == null)
                    obj.SetParameter(name, value, comment);
                else
                    obj.SetParameter(name, value, comment, valueComment);
            };

            this.ParameterList = new List<Parameter>();
            foreach (var param in obj)
            {
                ParameterList.Add(new Parameter(param));
            }
        }
    }
}
