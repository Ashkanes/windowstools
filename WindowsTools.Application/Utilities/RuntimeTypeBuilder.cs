using System.Collections;
using System.Reflection;
using System.Reflection.Emit;

namespace WindowsTools.Application.Utilities
{
    public static class RuntimeTypeBuilder
    {
        private static readonly AssemblyBuilder _asmBuilder = AssemblyBuilder.DefineDynamicAssembly(
            new AssemblyName("DynamicBusinessObjects"), AssemblyBuilderAccess.Run);

        private static readonly ModuleBuilder _moduleBuilder = _asmBuilder.DefineDynamicModule("MainModule");

        private static readonly Dictionary<string, Type> _builtTypes = new();

        public static object BuildFromJson(string typeName, object jsonData)
        {
            var type = BuildType(typeName, jsonData);
            return BuildObject(jsonData, type);
        }

        private static Type BuildType(string typeName, object jsonData)
        {
            if (jsonData is IDictionary<string, object> dict)
            {
                if (_builtTypes.ContainsKey(typeName))
                    return _builtTypes[typeName];

                var tb = _moduleBuilder.DefineType(typeName, TypeAttributes.Public);
                foreach (var kvp in dict)
                {
                    var propType = DetermineType(kvp.Key, kvp.Value);
                    CreateProperty(tb, kvp.Key, propType);
                }

                var finalType = tb.CreateType();
                _builtTypes[typeName] = finalType;
                return finalType;
            }

            throw new ArgumentException("Unsupported JSON root type.");
        }

        private static Type DetermineType(string name, object value)
        {
            if (value == null) return typeof(string);
            if (value is string) return typeof(string);
            if (value is long or int) return typeof(int);
            if (value is double or float or decimal) return typeof(double);
            if (value is bool) return typeof(bool);

            if (value is IDictionary<string, object> nestedObj)
            {
                return BuildType(name + "_Type", nestedObj);
            }

            if (value is IList list && list.Count > 0)
            {
                var element = list[0];
                var elementType = DetermineType(name + "_Item", element);
                return typeof(List<>).MakeGenericType(elementType);
            }

            return typeof(string); // fallback
        }

        private static void CreateProperty(TypeBuilder tb, string propName, Type propType)
        {
            var field = tb.DefineField($"_{propName}", propType, FieldAttributes.Private);
            var property = tb.DefineProperty(propName, PropertyAttributes.HasDefault, propType, null);

            var getMethod = tb.DefineMethod($"get_{propName}",
                MethodAttributes.Public | MethodAttributes.SpecialName | MethodAttributes.HideBySig,
                propType, Type.EmptyTypes);

            var getIL = getMethod.GetILGenerator();
            getIL.Emit(OpCodes.Ldarg_0);
            getIL.Emit(OpCodes.Ldfld, field);
            getIL.Emit(OpCodes.Ret);

            var setMethod = tb.DefineMethod($"set_{propName}",
                MethodAttributes.Public | MethodAttributes.SpecialName | MethodAttributes.HideBySig,
                null, new[] { propType });

            var setIL = setMethod.GetILGenerator();
            setIL.Emit(OpCodes.Ldarg_0);
            setIL.Emit(OpCodes.Ldarg_1);
            setIL.Emit(OpCodes.Stfld, field);
            setIL.Emit(OpCodes.Ret);

            property.SetGetMethod(getMethod);
            property.SetSetMethod(setMethod);
        }

        private static object BuildObject(object jsonData, Type type)
        {
            var instance = Activator.CreateInstance(type);

            if (jsonData is IDictionary<string, object> dict)
            {
                foreach (var kvp in dict)
                {
                    var prop = type.GetProperty(kvp.Key);
                    if (prop == null) continue;

                    var value = ConvertValue(kvp.Value, prop.PropertyType);
                    prop.SetValue(instance, value);
                }
            }

            return instance;
        }

        private static object ConvertValue(object value, Type targetType)
        {
            if (value == null) return null;

            if (targetType == typeof(string)) return value.ToString();
            if (targetType == typeof(int)) return Convert.ToInt32(value);
            if (targetType == typeof(double)) return Convert.ToDouble(value);
            if (targetType == typeof(bool)) return Convert.ToBoolean(value);

            if (targetType.IsGenericType &&
                targetType.GetGenericTypeDefinition() == typeof(List<>))
            {
                var elementType = targetType.GetGenericArguments()[0];
                var list = (IList)Activator.CreateInstance(targetType);
                var jsonList = value as IList;

                foreach (var item in jsonList)
                {
                    var converted = ConvertValue(item, elementType);
                    list.Add(converted);
                }

                return list;
            }

            if (value is IDictionary<string, object> nestedDict)
            {
                return BuildObject(nestedDict, targetType);
            }

            return value;
        }
    }
}
