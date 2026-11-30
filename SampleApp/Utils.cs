using System.IO;

namespace SampleApp;

public static class Utils
{
	static DirectoryInfo _outputDir;
	public static DirectoryInfo OutputDir
	{
		get
		{
			return _outputDir;
		}
		set
		{
			_outputDir = value;
			if (!_outputDir.Exists)
			{
				_outputDir.Create();
			}
		}
	}
	public static FileInfo GetFileInfo(string file) => GetFileInfo(file, true);

	public static FileInfo GetFileInfo(string file, bool deleteIfExists) => GetFileInfo(OutputDir, file, deleteIfExists);

	public static FileInfo GetFileInfo(DirectoryInfo altOutputDir, string file) => GetFileInfo(altOutputDir, file, true);

	public static FileInfo GetFileInfo(DirectoryInfo altOutputDir, string file, bool deleteIfExists)
	{
		var fi = new FileInfo(altOutputDir.FullName + Path.DirectorySeparatorChar + file);
		if (deleteIfExists && fi.Exists)
		{
			fi.Delete();  // ensures we create a new workbook
		}

		return fi;
	}

	internal static DirectoryInfo GetDirectoryInfo(string directory)
	{
		var di = new DirectoryInfo(_outputDir.FullName + Path.DirectorySeparatorChar + directory);
		if (!di.Exists)
		{
			di.Create();
		}

		return di;
	}
}
