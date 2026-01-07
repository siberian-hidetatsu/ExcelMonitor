using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace ExcelMonitor
{
	public partial class ExcelMonitorForm : Form
	{
#if false
		[DllImport("kernel32.dll")]
		static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);

		[DllImport("user32.dll", SetLastError = true)]
		static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		static extern bool IsWindow(IntPtr hWnd);

		const uint WAIT_OBJECT_0 = 0x00000000;
#endif

		private readonly StringBuilder _messages = new StringBuilder();

		public ExcelMonitorForm()
		{
			InitializeComponent();

			textBoxExcelFile.Text = @"C:\Users\Hidetatsu\Desktop\TEST.xlsx";
			//textBoxStartOption.Text = "/x";
		}

		private async void ButtonStart_Click(object sender, EventArgs e)
		{
			textBoxMessages.Text = "";
			textBoxMessages.Update();

			buttonStart.Enabled = false;

			this.Hide();
			this.Refresh();

#if true
			var ret = await CallFunction();
#else
#if true
			ExcelMoniitorClass monitorClass = new ExcelMoniitorClass(textBoxExcelFile.Text, textBoxStartOption.Text);

			// コールバック関数を設定
			monitorClass.OnLogMessage = DispEventLog;

			// Excelが閉じられるまで監視する
			await monitorClass.MonitorExcelUntilClosedAsync();
#else
			messages.Clear();

			// 例3: FindWindowを使った監視（最も確実）
			await MonitorExcelProcessOnlyAsync(textBoxExcelFile.Text);
#endif
			//textBoxMessages.Text = messages.ToString();
#endif

			this.Show();
			this.Refresh();

			buttonStart.Enabled = true;
		}

#if false
		/// <summary>
		/// プロセス監視 + ファイルロック監視版（/x オプションで新規プロセス起動）
		/// </summary>
		public async Task MonitorExcelProcessOnlyAsync(string excelFilePath, int timeoutSeconds = 1800)
		{
			string option = "/x";
			// Excelを起動
			ProcessStartInfo startInfo = new ProcessStartInfo
			{
				FileName = "Excel.exe",
				Arguments = $"{option} {excelFilePath}",
				UseShellExecute = true
			};

			Process process = Process.Start(startInfo);
			if (process == null)
			{
				throw new InvalidOperationException("Excelの起動に失敗しました");
			}

			int processId = process.Id;
			DispEventLog($"Excel起動: PID={processId}");

			// ウィンドウタイトルを取得（ファイル名が現れるまで待機）
			string windowTitle = await GetExcelWindowTitleAsync(process, excelFilePath);
			DispEventLog($"監視対象ウィンドウ: {windowTitle}");

			DispEventLog("Excelの終了を待機中...");

			using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(timeoutSeconds)))
			{
				try
				{
					// Task1: プロセス監視（WaitForSingleObject使用）
					var processTask = Task.Run(() =>
					{
						try
						{
							IntPtr handle = process.Handle;

							// CancellationTokenをチェックしながらWaitForSingleObjectを呼ぶ
							while (!cts.Token.IsCancellationRequested)
							{
								// 500msタイムアウトでWaitForSingleObject
								uint result = WaitForSingleObject(handle, 500);

								if (result == WAIT_OBJECT_0)
								{
									// プロセスが終了した
									DispEventLog($"プロセス監視: プロセス終了検知 (PID={processId})");
									return;
								}
								// result == WAIT_TIMEOUT の場合は再度ループ
							}
						}
						catch (ObjectDisposedException)
						{
							// CancellationTokenSourceが破棄された（他のタスクが先に完了した）
							DispEventLog("プロセス監視: キャンセルされました");
						}
					}, cts.Token);

#if true
					// Task2: ファイルロック監視
					var fileTask = Task.Run(async () =>
					{
						// Excelが完全に起動してファイルをロックするまで待つ
						bool fileIsLocked = false;
						int startupRetries = 0;

						while (startupRetries < 20 && !cts.Token.IsCancellationRequested)
						{
							if (!CanAccessFile(excelFilePath))
							{
								// ファイルがロックされた = Excel起動完了
								fileIsLocked = true;
								DispEventLog("ファイルロック監視: Excelがファイルをロックしました");
								break;
							}
							await Task.Delay(100, cts.Token);
							startupRetries++;
						}

						if (!fileIsLocked)
						{
							DispEventLog("警告: Excelがファイルをロックしませんでした");
						}

						// ファイルが解放されるまで監視
						while (!cts.Token.IsCancellationRequested)
						{
							await Task.Delay(500, cts.Token);

							if (IsExcelReallyFinished(process, excelFilePath))
							{
								DispEventLog("ファイルロック監視: 完全終了検知");
								return;
							}
						}
					}, cts.Token);
#else
					// Task2: ファイルロック監視
					var fileTask = Task.Run(async () =>
					{
						// 最初は少し待つ（Excelが完全に起動するまで）
						await Task.Delay(1000, cts.Token);

						while (!cts.Token.IsCancellationRequested)
						{
							await Task.Delay(500, cts.Token);

							if (IsExcelReallyFinished(process, excelFilePath))
							{
								DispEventLog("ファイルロック監視: 完全終了検知");
								return;
							}
						}
					}, cts.Token);
#endif

					// Task3: ウィンドウ監視
					var windowTask = Task.Run(async () =>
					{
						IntPtr hWnd = IntPtr.Zero;

						// ウィンドウハンドルを取得
						int findRetries = 0;
						while (hWnd == IntPtr.Zero && findRetries < 20 && !cts.Token.IsCancellationRequested)
						{
							hWnd = FindWindow(null, windowTitle);
							if (hWnd == IntPtr.Zero)
							{
								await Task.Delay(500, cts.Token);
								findRetries++;
							}
						}

						if (hWnd != IntPtr.Zero)
						{
							DispEventLog($"ウィンドウ監視開始: ハンドル=0x{hWnd.ToString("X")}");

							// ウィンドウが閉じられるまで監視
							while (!cts.Token.IsCancellationRequested)
							{
								if (!IsWindow(hWnd))
								{
									DispEventLog("ウィンドウ監視: ウィンドウが閉じられました");
									return;
								}
								await Task.Delay(500, cts.Token);
							}
						}
						else
						{
							DispEventLog("ウィンドウ監視: ウィンドウハンドルを取得できませんでした（スキップ）");
							await Task.Delay(Timeout.Infinite, cts.Token);
						}
					}, cts.Token);

					// どれか先に完了した方で判定
					await Task.WhenAny(processTask, fileTask, windowTask);
					cts.Cancel();

					DispEventLog("Excelの監視完了");
				}
				catch (OperationCanceledException)
				{
					DispEventLog("タイムアウトしました");
				}
			}
		}

		/// <summary>
		/// Excelのウィンドウタイトルを非同期で取得（ファイル名が現れるまで待機）
		/// </summary>
		private async Task<string> GetExcelWindowTitleAsync(Process process, string filePath)
		{
			string fileName = Path.GetFileNameWithoutExtension(filePath);

			// 起動完了まで待機（最大10秒）
			int maxRetries = 20;
			int retryCount = 0;

			while (retryCount < maxRetries)
			{
				process.Refresh();
				string currentTitle = process.MainWindowTitle;

				// ファイル名を含むタイトルが取得できるまで待つ
				// "起動しています - Excel" や空文字列は除外
				if (!string.IsNullOrEmpty(currentTitle) &&
					!currentTitle.Contains("起動しています") &&
					!currentTitle.Equals("Excel") &&
					currentTitle.Contains(fileName))
				{
					return currentTitle;
				}

				await Task.Delay(500);
				retryCount++;
			}

			// タイムアウトした場合は最後に取得できたタイトルまたは推測値を返す
#if false
			process.Refresh();
			if (!string.IsNullOrEmpty(process.MainWindowTitle))
			{
				DispEventLog($"警告: ファイル名を含むタイトルを取得できませんでした。現在のタイトルを使用: {process.MainWindowTitle}");
				return process.MainWindowTitle;
			}
#endif

			// 推測値
			string expectedTitle = $"{Path.GetFileName(filePath)} - Excel";
			DispEventLog($"警告: ウィンドウタイトルを取得できませんでした。推測値を使用: {expectedTitle}");
			return expectedTitle;
		}

		/// <summary>
		/// Excelが本当に終了したかを複数の条件でチェック
		/// </summary>
		public bool IsExcelReallyFinished(Process process, string filePath)
		{
			// 条件1: プロセスが終了している
			try
			{
				if (!process.HasExited)
				{
					return false;
				}
			}
			catch (InvalidOperationException)
			{
				// プロセスがすでに解放されている
			}

			// 条件2: ファイルがロックされていない
			if (!CanAccessFile(filePath))
			{
				return false;
			}

			// 条件3: Excelの一時ファイルが削除されている
			string tempFile = Path.Combine(Path.GetDirectoryName(filePath), $"~${Path.GetFileName(filePath)}");
			if (File.Exists(tempFile))
			{
				return false;
			}

			return true;
		}

		/// <summary>
		/// ファイルに排他的にアクセスできるかチェック
		/// </summary>
		private bool CanAccessFile(string filePath)
		{
			try
			{
				using (FileStream fs = File.Open(filePath,
					FileMode.Open,
					FileAccess.ReadWrite,
					FileShare.None))
				{
					return true;
				}
			}
			catch (IOException)
			{
				return false;
			}
			catch (UnauthorizedAccessException)
			{
				return false;
			}
			catch (Exception ex)
			{
				DispEventLog($"ファイルアクセスチェック中にエラー: {ex.Message}");
				return false;
			}
		}
#endif

		private async Task<bool> CallFunction()
		{
			ExcelMoniitorClass monitorClass = new ExcelMoniitorClass(textBoxExcelFile.Text, textBoxStartOption.Text)
			{
				// コールバック関数を設定
				OnLogMessage = DispEventLog
			};

			// Excelが閉じられるまで監視する
			await monitorClass.MonitorExcelUntilClosedAsync();

			return true;
		}

		private void DispEventLog(string message)
		{
			try
			{
				if (textBoxMessages.InvokeRequired)
				{
					textBoxMessages.Invoke(new Action<string>(DispEventLog), message);
				}
				else
				{
					_messages.AppendLine($"{DateTime.Now:yyyy/MM/dd HH:mm:ss:fff}	{message}");
					textBoxMessages.Text += $"{DateTime.Now:yyyy/MM/dd HH:mm:ss:fff} {message}{Environment.NewLine}";
				}
			}
			catch (Exception ex)
			{
				Debug.WriteLine(ex);
			}
		}

		private void ExcelMonitorForm_FormClosing(object sender, FormClosingEventArgs e)
		{

		}

#if false
		/// <summary>
		/// ファイルロックのみで監視（フォールバック用）
		/// </summary>
		private async Task MonitorByFileLockOnly(string filePath, CancellationToken cancellationToken)
		{
			DispEventLog("ファイルロック監視モードに切り替え");

			while (!cancellationToken.IsCancellationRequested)
			{
				await Task.Delay(1000, cancellationToken);

				if (CanAccessFile(filePath))
				{
					// 一時ファイルもチェック
					string tempFile = Path.Combine(
						Path.GetDirectoryName(filePath),
						"~$" + Path.GetFileName(filePath)
					);

					if (!File.Exists(tempFile))
					{
						DispEventLog("ファイルロック監視: 完全終了検知");
						break;
					}
				}
			}
		}

		/// <summary>
		/// FindWindowを使った監視版
		/// ウィンドウハンドルの存在を直接チェック
		/// </summary>
		private async Task MonitorExcelWithWindowAsync(string excelFilePath, int timeoutSeconds = 300)
		{
			ProcessStartInfo psi = new ProcessStartInfo(excelFilePath)
			{
				Arguments = $"/x {excelFilePath}"
			};

			Process process = Process.Start(psi);
			if (process == null)
			{
				throw new InvalidOperationException("Excelの起動に失敗しました");
			}

			// Excelウィンドウが表示されるまで少し待つ
			await Task.Delay(1000);

#if false
			// ウィンドウタイトルを取得
			process.Refresh();
			string windowTitle = GetExcelWindowTitle(process, excelFilePath);
			DispEventLog($"監視対象ウィンドウ: {windowTitle}");
#endif
			DispEventLog("Excelの終了を待機中...");

			using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(timeoutSeconds)))
			{
#if false
				// Task1: ウィンドウ監視
				var windowTask = Task.Run(async () =>
				{
					IntPtr hWnd = IntPtr.Zero;

					// 最初にウィンドウハンドルを取得
					int findRetries = 0;
					while (hWnd == IntPtr.Zero && findRetries < 20 && !cts.Token.IsCancellationRequested)
					{
						hWnd = FindWindow(null, windowTitle);
						if (hWnd == IntPtr.Zero)
						{
							await Task.Delay(500, cts.Token);
							findRetries++;
						}
					}

					if (hWnd != IntPtr.Zero)
					{
						DispEventLog($"ウィンドウハンドルを取得しました (0x{hWnd.ToString("X")})");

						// ウィンドウが閉じられるまで監視
						while (!cts.Token.IsCancellationRequested)
						{
							if (!IsWindow(hWnd))
							{
								DispEventLog("ウィンドウ監視: ウィンドウが閉じられました");
								return;
							}
							await Task.Delay(500, cts.Token);
						}
					}
					else
					{
						DispEventLog("警告: ウィンドウハンドルを取得できませんでした");
					}
				}, cts.Token);
#endif
#if false
				// Task2: ファイルロック監視
				var fileTask = Task.Run(async () =>
				{
					while (!cts.Token.IsCancellationRequested)
					{
						await Task.Delay(500, cts.Token);

						if (IsExcelReallyFinished(process, excelFilePath))
						{
							DispEventLog("ファイルロック監視: 完全終了検知");
							return;
						}
					}
				}, cts.Token);
#endif
				// Task3: プロセス監視（WaitForSingleObject使用）
				// 注意: Process.Start()が既存のExcelプロセスを返す場合、
				// そのハンドルは既にシグナル状態の可能性があるため、
				// プロセスIDをチェックして実際に監視すべきプロセスか確認
				IntPtr handle = process.Handle;
				int processId = process.Id;

				var processTask = Task.Run(async () =>
				{
					// プロセスが実際に実行中か確認
					try
					{
						if (process.HasExited)
						{
							DispEventLog("プロセス監視: プロセスは既に終了しています（スキップ）");
							// 終了状態なので無限待機（他のタスクに任せる）
							await Task.Delay(Timeout.Infinite, cts.Token);
							return;
						}
					}
					catch
					{
						// アクセスできない場合もスキップ
						await Task.Delay(Timeout.Infinite, cts.Token);
						return;
					}

					// プロセスが実行中の場合のみWaitForSingleObjectを使用
					uint result = WaitForSingleObject(handle, 0xFFFFFFFF); // INFINITE

					// 本当に終了したか再確認
					try
					{
						process.Refresh();
						if (process.HasExited)
						{
							DispEventLog("プロセス監視: プロセス終了検知");
						}
						else
						{
							DispEventLog("プロセス監視: WaitForSingleObjectが返りましたがプロセスは実行中");
						}
					}
					catch
					{
						DispEventLog("プロセス監視: プロセスにアクセスできません");
					}
				}, cts.Token);

				try
				{
					// 最初に完了したタスクで判定
					//await Task.WhenAny(windowTask, fileTask, processTask);
					//await Task.WhenAny(fileTask, processTask);
					await Task.WhenAny(processTask);
					cts.Cancel();

					DispEventLog("Excelが完全に終了しました");
				}
				catch (OperationCanceledException)
				{
					DispEventLog("タイムアウトしました");
				}
			}
		}

		/// <summary>
		/// ExcelのウィンドウタイトルをProcessから取得
		/// </summary>
		private string GetExcelWindowTitle(Process process, string filePath)
		{
			try
			{
				string fileName = Path.GetFileNameWithoutExtension(filePath);
				string expectedTitle = $"{fileName} - Excel";

				// 起動完了まで待機（最大10秒）
				int maxRetries = 20;
				int retryCount = 0;

				while (retryCount < maxRetries)
				{
					process.Refresh();
					string currentTitle = process.MainWindowTitle;

					// "起動しています - Excel" や空でない、実際のファイル名を含むタイトルまで待つ
					if (!string.IsNullOrEmpty(currentTitle) &&
						!currentTitle.Contains("起動しています") &&
						!currentTitle.Equals("Excel"))
					{
						DispEventLog($"ウィンドウタイトル確定: {currentTitle}");
						return currentTitle;
					}

					Thread.Sleep(500);
					retryCount++;
				}

				// タイムアウトした場合は最後に取得できたタイトルを返す
				process.Refresh();
				if (!string.IsNullOrEmpty(process.MainWindowTitle))
				{
					DispEventLog($"警告: タイムアウト。現在のタイトルを使用: {process.MainWindowTitle}");
					return process.MainWindowTitle;
				}

				// それでも取得できない場合は推測
				DispEventLog($"警告: ウィンドウタイトルを取得できませんでした。推測値を使用: {expectedTitle}");
				return expectedTitle;
			}
			catch (Exception ex)
			{
				DispEventLog($"ウィンドウタイトル取得エラー: {ex.Message}");
				string fileName = Path.GetFileNameWithoutExtension(filePath);
				return $"{fileName} - Excel";
			}
		}
#endif
	}
}
