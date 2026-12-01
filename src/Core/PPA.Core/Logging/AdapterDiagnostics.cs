using System;
using System.Runtime.InteropServices;

namespace PPA.Logging
{
	/// <summary>
	/// 适配器层静态诊断通道。
	/// 适配器上下文（CellContext/TableContext 等）由工厂临时创建、无法通过 DI 获得 <see cref="ILogger"/>，
	/// 历史上只能用空 catch 静默吞掉异常，导致「宿主不支持某成员」与「COM 链路真实故障」无法区分。
	/// 宿主在容器初始化后写入 <see cref="Logger"/>；未注入时所有调用均为 no-op（与旧行为一致）。
	/// </summary>
	public static class AdapterDiagnostics
	{
		private static ILogger _logger;

		/// <summary>诊断日志器（由宿主启动时注入，Dispose 时重置为 null）。</summary>
		public static ILogger Logger
		{
			get => _logger;
			set => _logger = value;
		}

		/// <summary>
		/// 记录一次「已降级处理」的异常：
		/// 成员不支持 / 宿主对象缺席（未运行、已关闭）→ Debug；其余 → Warning。
		/// 不改变调用方的吞异常语义，仅补齐可诊断性。
		/// </summary>
		public static void Catch(Exception ex, string member)
		{
			var logger = _logger;
			if (logger == null) return;

			if (IsMemberNotSupported(ex) || IsExpectedComAbsence(ex))
			{
				logger.LogDebug($"[Adapter] {member}: 宿主成员不可用，已降级处理: {ex?.Message}");
			}
			else
			{
				logger.LogWarning($"[Adapter] {member}: COM 调用异常，已降级处理: {ex?.Message}");
			}
		}

		/// <summary>记录调试信息（宿主未注入日志器时为 no-op）。</summary>
		public static void Debug(string message) => _logger?.LogDebug(message);

		/// <summary>
		/// 判断异常是否表示「宿主对象模型未暴露该成员」。
		/// WPS 与不同版本 PowerPoint 的对象模型差异会命中这些异常，应静默降级；
		/// 真实故障（RPC 断连、宿主崩溃等）不应命中。
		/// </summary>
		public static bool IsMemberNotSupported(Exception ex)
		{
			switch (ex)
			{
				case null:
					return false;
				case MissingMemberException: // 含子类 MissingMethodException / MissingFieldException
					return true;
				case System.Reflection.TargetInvocationException tie:
					return IsMemberNotSupported(tie.InnerException);
			}

			// dynamic 绑定失败（WPS 未暴露该属性/方法时的典型异常）。
			// 用类型名判断，避免 PPA.Core 强依赖 Microsoft.CSharp。
			if (string.Equals(ex.GetType().FullName,
				"Microsoft.CSharp.RuntimeBinder.RuntimeBinderException", StringComparison.Ordinal))
			{
				return true;
			}

			if (ex is COMException com)
			{
				uint hr = (uint)com.HResult;
				return hr == 0x80020006u  // DISP_E_UNKNOWNNAME：属性/方法名不存在
					|| hr == 0x80020004u  // DISP_E_PARAMNOTFOUND：参数不匹配
					|| hr == 0x8002802Bu; // TYPE_E_ELEMENTNOTFOUND：类型库元素缺失
			}

			return false;
		}

		/// <summary>
		/// 判断异常是否表示「宿主 COM 对象缺席」——探测型代码（找运行中的实例、
		/// 宿主已关闭文档等）的预期失败路径，不应刷 Warning。
		/// </summary>
		public static bool IsExpectedComAbsence(Exception ex)
		{
			if (ex is COMException com)
			{
				uint hr = (uint)com.HResult;
				return hr == 0x800401E3u  // MK_E_UNAVAILABLE：ROT 中无运行实例
					|| hr == 0x80040154u  // REGDB_E_CLASSNOTREG：ProgID 未注册
					|| hr == 0x80040155u  // CO_E_CLASSSTRING：类注册串无效
					|| hr == 0x80080005u; // CO_E_SERVER_EXEC_FAILURE：无法启动宿主
			}

			return false;
		}
	}
}
