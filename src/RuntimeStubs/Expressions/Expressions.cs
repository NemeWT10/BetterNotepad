// Code built at run time from expression trees. In this program only the runtime itself names it: for the spelling of Windows Presentation
// Foundation's own text boxes (spelling here has a way of its own), for binding to dynamic objects and for XmlSerializer. Nothing comes there,
// so the classes are only names.
using System.Collections.ObjectModel;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;

namespace System.Linq.Expressions
{
    internal static class Not
    {
        public static Exception Here => new NotSupportedException("This System.Linq.Expressions is a stand-in without content (src/RuntimeStubs/Expressions, why: src/RuntimeStubs/Directory.Build.props): expression trees and dynamic objects are left out of the published BetterNotepad.");
    }

    public abstract class Expression
    {
        public static BinaryExpression Assign(Expression left, Expression right) => throw Not.Here;
        public static MethodCallExpression Call(MethodInfo method, params Expression[]? arguments) => throw Not.Here;
        public static MethodCallExpression Call(Expression? instance, MethodInfo method, params Expression[]? arguments) => throw Not.Here;
        public static ConstantExpression Constant(object? value) => throw Not.Here;
        public static UnaryExpression Convert(Expression expression, Type type) => throw Not.Here;
        public static MemberExpression Field(Expression? expression, FieldInfo field) => throw Not.Here;
        public static Type GetDelegateType(params Type[] typeArgs) => throw Not.Here;
        public static Expression<T> Lambda<T>(Expression body, params ParameterExpression[]? parameters) => throw Not.Here;
        public static MemberExpression MakeMemberAccess(Expression? expression, MemberInfo member) => throw Not.Here;
        public static NewExpression New(ConstructorInfo constructor, params Expression[]? arguments) => throw Not.Here;
        public static ParameterExpression Parameter(Type type, string? name) => throw Not.Here;
        public static UnaryExpression Throw(Expression value, Type type) => throw Not.Here;
    }

    public abstract class LambdaExpression : Expression;

    public class Expression<T> : LambdaExpression
    {
        public T Compile() => throw Not.Here;
    }

    public class BinaryExpression : Expression;
    public class ConstantExpression : Expression;
    public class MemberExpression : Expression;
    public class MethodCallExpression : Expression;
    public class NewExpression : Expression;
    public class ParameterExpression : Expression;
    public sealed class UnaryExpression : Expression;
}

namespace System.Dynamic
{
    public interface IDynamicMetaObjectProvider
    {
        DynamicMetaObject GetMetaObject(Expression parameter);
    }

    public class DynamicObject : IDynamicMetaObjectProvider
    {
        protected DynamicObject() => throw Not.Here;

        public virtual DynamicMetaObject GetMetaObject(Expression parameter) => throw Not.Here;
        public virtual bool TryGetMember(GetMemberBinder binder, out object? result) => throw Not.Here;
        public virtual bool TrySetMember(SetMemberBinder binder, object? value) => throw Not.Here;
    }

    public abstract class BindingRestrictions
    {
        public static readonly BindingRestrictions Empty = null!;

        public static BindingRestrictions GetInstanceRestriction(Expression expression, object? instance) => throw Not.Here;
        public static BindingRestrictions GetTypeRestriction(Expression expression, Type type) => throw Not.Here;
        public BindingRestrictions Merge(BindingRestrictions restrictions) => throw Not.Here;
    }

    public sealed class CallInfo
    {
        public CallInfo(int argCount, params string[] argNames) => throw Not.Here;
    }

    public class DynamicMetaObject
    {
        public DynamicMetaObject(Expression expression, BindingRestrictions restrictions) => throw Not.Here;

        public Expression Expression => throw Not.Here;
        public bool HasValue => throw Not.Here;
        public Type LimitType => throw Not.Here;
        public BindingRestrictions Restrictions => throw Not.Here;
        public object? Value => throw Not.Here;
    }

    public abstract class DynamicMetaObjectBinder : CallSiteBinder
    {
        public virtual Type ReturnType => throw Not.Here;
    }

    public abstract class GetMemberBinder(string name, bool ignoreCase) : DynamicMetaObjectBinder
    {
        public string Name => name;
        public bool IgnoreCase => ignoreCase;
        public abstract DynamicMetaObject FallbackGetMember(DynamicMetaObject target, DynamicMetaObject? errorSuggestion);
    }

    public abstract class SetMemberBinder(string name, bool ignoreCase) : DynamicMetaObjectBinder
    {
        public string Name => name;
        public bool IgnoreCase => ignoreCase;
        public abstract DynamicMetaObject FallbackSetMember(DynamicMetaObject target, DynamicMetaObject value, DynamicMetaObject? errorSuggestion);
    }

    public abstract class GetIndexBinder(CallInfo callInfo) : DynamicMetaObjectBinder
    {
        public CallInfo CallInfo => callInfo;
        public abstract DynamicMetaObject FallbackGetIndex(DynamicMetaObject target, DynamicMetaObject[] indexes, DynamicMetaObject? errorSuggestion);
    }

    public abstract class SetIndexBinder(CallInfo callInfo) : DynamicMetaObjectBinder
    {
        public CallInfo CallInfo => callInfo;
        public abstract DynamicMetaObject FallbackSetIndex(DynamicMetaObject target, DynamicMetaObject[] indexes, DynamicMetaObject value, DynamicMetaObject? errorSuggestion);
    }
}

namespace System.Runtime.CompilerServices
{
    public abstract class CallSiteBinder
    {
        public virtual Expression Bind(object[] args, ReadOnlyCollection<ParameterExpression> parameters, object returnLabel) => throw Not.Here;
    }

    public class CallSite
    {
        public static CallSite Create(Type delegateType, CallSiteBinder binder) => throw Not.Here;
    }

    public class CallSite<T> : CallSite where T : class
    {
        public T Target = null!;

        public static CallSite<T> Create(CallSiteBinder binder) => throw Not.Here;
    }
}
