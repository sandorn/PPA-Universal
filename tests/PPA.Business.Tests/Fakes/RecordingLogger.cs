using System;
using System.Collections.Generic;
using PPA.Logging;

namespace PPA.Business.Tests.Fakes
{
	/// <summary>记录全部日志调用的 ILogger 假实现。</summary>
	public sealed class RecordingLogger : ILogger
	{
		public List<string> Entries { get; } = new List<string>();

		public void Log(LogLevel level, string message, Exception exception = null,
			string callerMethod = "", string callerFile = "") => Entries.Add($"{level}:{message}");
		public void LogInformation(string message, string callerMethod = "", string callerFile = "") => Entries.Add($"INFO:{message}");
		public void LogWarning(string message, string callerMethod = "", string callerFile = "") => Entries.Add($"WARN:{message}");
		public void LogDebug(string message, string callerMethod = "", string callerFile = "") => Entries.Add($"DEBUG:{message}");
		public void LogError(string message, Exception exception = null, string callerMethod = "", string callerFile = "") => Entries.Add($"ERROR:{message}");
	}
}
