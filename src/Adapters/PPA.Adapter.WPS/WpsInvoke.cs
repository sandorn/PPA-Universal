using System;
using System.Reflection;
using PPA.Logging;

namespace PPA.Adapter.WPS
{
	/// <summary>
	/// WPS 晚绑定调用统一入口（P13）。
	/// 背景：WPS 无官方托管 PIA，适配器以 dynamic 为主；本类把
	/// 「取属性 / 存属性 / 调方法 + 成员缺失降级」收口为可命名常量、可单点换策略的原语。
	/// 语义与 dynamic 一致（IDispatch 后期绑定），成员不存在/取不到时返回默认值并走
	/// <see cref="AdapterDiagnostics"/> 分级日志，不抛出。
	/// 新代码优先使用本类；存量 dynamic 调用按触碰即迁移渐进收敛。
	/// </summary>
	public static class WpsInvoke
	{
		/// <summary>WPS 常用成员名常量（拼写收口，避免字符串散落）。</summary>
		public static class Members
		{
			public const string Application = "Application";
			public const string ActivePresentation = "ActivePresentation";
			public const string ActiveWindow = "ActiveWindow";
			public const string Presentation = "Presentation";
			public const string Slides = "Slides";
			public const string Shapes = "Shapes";
			public const string Shape = "Shape";
			public const string TextFrame = "TextFrame";
			public const string TextRange = "TextRange";
			public const string Text = "Text";
			public const string Fill = "Fill";
			public const string Borders = "Borders";
			public const string Line = "Line";
			public const string Weight = "Weight";
			public const string Color = "Color";
			public const string Visible = "Visible";
			public const string BackColor = "BackColor";
			public const string ForeColor = "ForeColor";
			public const string Row = "Row";
			public const string Column = "Column";
			public const string Width = "Width";
			public const string Height = "Height";
			public const string Left = "Left";
			public const string Top = "Top";
			public const string Name = "Name";
			public const string Count = "Count";
			public const string Type = "Type";
			public const string SelectedItems = "SelectedItems";
		}

		/// <summary>读取属性/字段；成员不存在、目标为 null 或异常时返回 false。</summary>
		public static bool TryGet(object target, string name, out object value)
		{
			value = null;
			if (target == null || string.IsNullOrEmpty(name)) return false;

			try
			{
				value = target.GetType().InvokeMember(
					name, BindingFlags.GetProperty | BindingFlags.Instance | BindingFlags.Public,
					null, target, null);
				return true;
			}
			catch (Exception ex)
			{
				AdapterDiagnostics.Catch(ex, "WpsInvoke.Get:" + name);
				return false;
			}
		}

		/// <summary>读取属性并转型；失败返回 fallback。</summary>
		public static T Get<T>(object target, string name, T fallback = default(T))
		{
			if (!TryGet(target, name, out var raw) || raw == null) return fallback;
			try { return (T)Convert.ChangeType(raw, typeof(T)); }
			catch (InvalidCastException) { return fallback; }
			catch (FormatException) { return fallback; }
		}

		/// <summary>写入属性；失败返回 false（记录诊断，不抛出）。</summary>
		public static bool TrySet(object target, string name, object value)
		{
			if (target == null || string.IsNullOrEmpty(name)) return false;

			try
			{
				target.GetType().InvokeMember(
					name, BindingFlags.SetProperty | BindingFlags.Instance | BindingFlags.Public,
					null, target, new[] { value });
				return true;
			}
			catch (Exception ex)
			{
				AdapterDiagnostics.Catch(ex, "WpsInvoke.Set:" + name);
				return false;
			}
		}

		/// <summary>调用方法；失败返回 false（记录诊断，不抛出）。</summary>
		public static bool TryCall(object target, string name, out object result, params object[] args)
		{
			result = null;
			if (target == null || string.IsNullOrEmpty(name)) return false;

			try
			{
				result = target.GetType().InvokeMember(
					name, BindingFlags.InvokeMethod | BindingFlags.Instance | BindingFlags.Public,
					null, target, args);
				return true;
			}
			catch (Exception ex)
			{
				AdapterDiagnostics.Catch(ex, "WpsInvoke.Call:" + name);
				return false;
			}
		}

		/// <summary>沿属性链取值（任一环失败即返回 false），如 GetPath(cell, "Shape", "TextFrame", "TextRange")。</summary>
		public static bool TryGetPath(object target, out object value, params string[] path)
		{
			var current = target;
			value = null;
			if (current == null || path == null || path.Length == 0) return false;

			foreach (var name in path)
			{
				if (!TryGet(current, name, out current) || current == null)
				{
					value = null;
					return false;
				}
			}
			value = current;
			return true;
		}
	}
}
