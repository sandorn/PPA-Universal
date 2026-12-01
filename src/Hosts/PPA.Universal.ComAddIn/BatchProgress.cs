using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace PPA.Universal.ComAddIn
{
	/// <summary>
	/// 批处理进度浮窗（P7）：宿主无 PowerPoint StatusBar 文本 API，
	/// 采用置顶小窗显示「已处理 i/n」，关闭窗口即请求中止当前批次。
	/// 全程 try/catch 降级——进度提示属锦上添花，任何失败都不得影响批处理本体。
	/// 仅在 Ribbon 主线程（STA UI 线程）使用；Step 内部 DoEvents 泵消息。
	/// </summary>
	internal sealed class BatchProgress : IDisposable
	{
		private readonly string _title;
		private readonly int _total;
		private readonly CancellationTokenSource _cts = new CancellationTokenSource();
		private Form _form;
		private Label _label;
		private bool _disposed;

		private BatchProgress(string title, int total)
		{
			_title = title ?? "批量处理";
			_total = total;
			if (total <= 0) return; // 总数未知或为 0：静默模式，不建窗

			try
			{
				_label = new Label
				{
					AutoSize = false,
					Dock = DockStyle.Fill,
					TextAlign = ContentAlignment.MiddleCenter,
					Padding = new Padding(12, 8, 12, 8)
				};
				_form = new Form
				{
					FormBorderStyle = FormBorderStyle.FixedSingle,
					ControlBox = true,
					MinimizeBox = false,
					MaximizeBox = false,
					ShowInTaskbar = false,
					TopMost = true,
					Text = "PPA 批处理",
					ClientSize = new System.Drawing.Size(320, 44),
					StartPosition = FormStartPosition.CenterScreen,
					Opacity = 0.92
				};
				_form.Controls.Add(_label);
				// 关闭窗口 = 请求中止；窗体保留到 Dispose（批处理结束）真正关闭
				_form.FormClosing += (s, e) =>
				{
					if (!_disposed)
					{
						e.Cancel = true;
						_cts.Cancel();
						try { if (_label != null) _label.Text = "正在中止剩余处理…"; } catch { }
					}
				};
				UpdateText(0);
				_form.Show();
				_form.Refresh();
			}
			catch (Exception)
			{
				// UI 构建失败：静默降级，批处理照常进行
				try { _form?.Dispose(); } catch { }
				_form = null;
				_label = null;
			}
		}

		/// <summary>创建进度浮窗；total&lt;=0 时返回静默实例（不建窗，仅可跟踪取消）。</summary>
		public static BatchProgress Begin(string title, int total) => new BatchProgress(title, total);

		/// <summary>用户是否已请求中止。</summary>
		public bool CancelRequested => _cts.IsCancellationRequested;

		/// <summary>供业务层循环检查的取消令牌。</summary>
		public CancellationToken Token => _cts.Token;

		/// <summary>
		/// 记录完成一项并刷新界面（泵消息处理用户关闭操作）。
		/// 返回 false 表示用户已请求中止，调用方应立即停止后续批次。
		/// </summary>
		public bool Step(int done)
		{
			if (_cts.IsCancellationRequested) return false;
			UpdateText(done);
			Pump();
			return !_cts.IsCancellationRequested;
		}

		/// <summary>适配业务层 IProgress 回调（内部仍走 Step 泵消息）。</summary>
		public IProgress<int> ToProgress()
		{
			return new SyncProgress(this);
		}

		private void UpdateText(int done)
		{
			try
			{
				if (_label != null)
					_label.Text = _total > 0
						? $"{_title}：已处理 {done}/{_total}（关闭窗口可中止）"
						: $"{_title}：已处理 {done}（关闭窗口可中止）";
			}
			catch { }
		}

		private void Pump()
		{
			try
			{
				if (_form != null && !_form.IsDisposed)
				{
					_label?.Update();
					Application.DoEvents();
				}
			}
			catch { }
		}

		/// <summary>同步回调版 IProgress（Progress&lt;T&gt; 经 SynchronizationContext 投递，在阻塞主线程场景不会触发，故自实现）。</summary>
		private sealed class SyncProgress : IProgress<int>
		{
			private readonly BatchProgress _owner;
			public SyncProgress(BatchProgress owner) { _owner = owner; }
			public void Report(int value) => _owner.Step(value);
		}

		public void Dispose()
		{
			if (_disposed) return;
			_disposed = true;
			try { _form?.Close(); } catch { }
			try { _form?.Dispose(); } catch { }
			try { _cts?.Dispose(); } catch { }
			_form = null;
			_label = null;
		}
	}
}
