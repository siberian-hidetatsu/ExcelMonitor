using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace ExcelMonitor
{
	public class ExcelMoniitorClass
	{
		// コールバック関数のデリゲート
		public Action<string> OnLogMessage { get; set; }

		// ログ出力用のヘルパーメソッド
		private void Log(string message)
		{
			OnLogMessage?.Invoke(message);
		}

		[DllImport("kernel32.dll")]
		static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);

		[DllImport("user32.dll", SetLastError = true)]
		static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		static extern bool IsWindow(IntPtr hWnd);

		private const uint WAIT_OBJECT_0 = 0x00000000;

		// Excel のファイル パス
		private readonly string _excelFilePath;

		// Excel の起動オプション
		private readonly string _option;

		// Excel の終了を監視するタイムアウト（秒）
		private readonly int _timeoutSeconds;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="excelFilePath"></param>
		/// <param name="option"></param>
		/// <param name="timeoutSeconds"></param>
		public ExcelMoniitorClass(string excelFilePath, string option = "/x", int timeoutSeconds = 1800)
		{
			_excelFilePath = excelFilePath;
			_option = option;
			_timeoutSeconds = timeoutSeconds;

			// /x:新規プロセス オプション無し？
			if (!_option.Contains("/x"))
			{
				// /x オプションを強制とする
				_option = $"{_option} /x".Trim();
			}
		}

		/// <summary>
		/// Excelが閉じられるまで監視する
		/// </summary>
		public async Task MonitorExcelUntilClosedAsync()
		{
			// Excelを起動
			ProcessStartInfo startInfo = new ProcessStartInfo
			{
				FileName = "Excel.exe",
				Arguments = $"{_option} {_excelFilePath}",
				UseShellExecute = true
			};

			Process process = Process.Start(startInfo) ?? throw new InvalidOperationException("Excelの起動に失敗しました");
			int processId = process.Id;
			Log($"Excel起動: {_excelFilePath} {_option} PID={processId}");

			// ウィンドウタイトルを取得（ファイル名が現れるまで待機）
			string windowTitle = await GetExcelWindowTitleAsync(process);
			Log($"監視対象ウィンドウ: {windowTitle}");

			Log("Excelの終了を待機中...");

			using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(_timeoutSeconds)))
			{
				try
				{
					#region Task1: プロセス監視（WaitForSingleObject使用）
					var processTask = Task.Run(() =>
					{
						try
						{
							IntPtr handle = process.Handle;

							// CancellationTokenをチェックしながらWaitForSingleObjectを呼ぶ
							while (!cts.Token.IsCancellationRequested)
							{
#if true
								// /x オプション無しで起動された場合、WaitForSingleObject での待機は出来ない。
								// 他の Excel が開いていると、直ぐに抜けるので。
								// 500msタイムアウトでWaitForSingleObject
								uint result = WaitForSingleObject(handle, 500);

								if (result == WAIT_OBJECT_0)
								{
									// プロセスが終了した
									Log($"プロセス監視: プロセス終了検知 (PID={processId})");
									return;
								}
								else
								{
									// result == WAIT_TIMEOUT の場合は再度ループ
								}
#endif
							}
						}
						catch (ObjectDisposedException)
						{
							// CancellationTokenSourceが破棄された（他のタスクが先に完了した）
							Log("プロセス監視: キャンセルされました");
						}
					}, cts.Token);
					#endregion

					#region Task2: ファイルロック監視
					var fileTask = Task.Run(async () =>
					{
						// Excelが完全に起動してファイルをロックするまで待機（最大2秒）
						bool fileIsLocked = false;

						const int maxRetries = 20;
						int startupRetries = 0;

						while (startupRetries < maxRetries && !cts.Token.IsCancellationRequested)
						{
							if (!CanAccessFile())
							{
								// ファイルがロックされた = Excel起動完了
								fileIsLocked = true;
								Log("ファイルロック監視: Excelがファイルをロックしました");
								break;
							}
							await Task.Delay(100, cts.Token);
							startupRetries++;
						}

						if (!fileIsLocked)
						{
							Log("警告: Excelがファイルをロックしませんでした");
						}

						// ファイルが解放されるまで監視
						while (!cts.Token.IsCancellationRequested)
						{
#if true
							await Task.Delay(500, cts.Token);

							if (IsExcelReallyFinished(process))
							{
								Log("ファイルロック監視: 完全終了検知");
								return;
							}
#endif
						}
					}, cts.Token);
					#endregion

					#region Task3: ウィンドウ監視
					var windowTask = Task.Run(async () =>
					{
						// ウィンドウ ハンドルを取得するまで待機（最大10秒）
						IntPtr hWnd = IntPtr.Zero;

						const int maxRetries = 20;
						int findRetries = 0;

						while (hWnd == IntPtr.Zero && findRetries < maxRetries && !cts.Token.IsCancellationRequested)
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
							Log($"ウィンドウ監視開始: ハンドル=0x{hWnd.ToString("X")}");

							// ウィンドウが閉じられるまで監視
							while (!cts.Token.IsCancellationRequested)
							{
#if true
								if (!IsWindow(hWnd))
								{
									Log("ウィンドウ監視: ウィンドウが閉じられました");
									return;
								}
#endif
								await Task.Delay(500, cts.Token);
							}
						}
						else
						{
							Log("ウィンドウ監視: ウィンドウハンドルを取得できませんでした（スキップ）");
							await Task.Delay(Timeout.Infinite, cts.Token);
						}
					}, cts.Token);
					#endregion

					// どれか先に完了した方で判定
					await Task.WhenAny(processTask, fileTask, windowTask);
					cts.Cancel();

					Log("Excelの監視完了");
				}
				catch (OperationCanceledException)
				{
					Log("タイムアウトしました");
				}
			}
		}

		/// <summary>
		/// Excelのウィンドウタイトルを非同期で取得（ファイル名が現れるまで待機）
		/// </summary>
		private async Task<string> GetExcelWindowTitleAsync(Process process)
		{
			string fileName = Path.GetFileNameWithoutExtension(_excelFilePath);

			// 起動完了まで待機（最大10秒）
			const int maxRetries = 20;
			int retryCount = 0;

			while (retryCount < maxRetries)
			{
				process.Refresh();
				// /x オプション無しで起動された場合、下記の判定が必要。
				/*if (!_option.Contains("/x") && process.HasExited)
				{
					Log($"プロセスは終了しています");
					break;
				}*/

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
			/*process.Refresh();
			if (!string.IsNullOrEmpty(process.MainWindowTitle))
			{
				Log($"警告: ファイル名を含むタイトルを取得できませんでした。現在のタイトルを使用: {process.MainWindowTitle}");
				return process.MainWindowTitle;
			}*/

			// 推測値
			string expectedTitle = $"{Path.GetFileName(_excelFilePath)} - Excel";
			Log($"警告: ウィンドウタイトルを取得できませんでした。推測値を使用: {expectedTitle}");
			return expectedTitle;
		}

		/// <summary>
		/// Excelが本当に終了したかを複数の条件でチェック
		/// </summary>
		private bool IsExcelReallyFinished(Process process)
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
			if (!CanAccessFile())
			{
				return false;
			}

			// 条件3: Excelの一時ファイルが削除されている
			string tempFile = Path.Combine(Path.GetDirectoryName(_excelFilePath), $"~${Path.GetFileName(_excelFilePath)}");
			if (File.Exists(tempFile))
			{
				return false;
			}

			return true;
		}

		/// <summary>
		/// ファイルに排他的にアクセスできるかチェック
		/// </summary>
		private bool CanAccessFile()
		{
			try
			{
				using (FileStream fs = File.Open(_excelFilePath, FileMode.Open,	FileAccess.ReadWrite, FileShare.None))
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
				Log($"ファイルアクセスチェック中にエラー: {ex.Message}");
				return false;
			}
		}
	}
}
