using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;

namespace ExcelWorkbench
{
    // Every record: Int32 field count, followed by BinaryWriter UTF8 length-prefixed strings.
    public static class DiskRows
    {
        public sealed class Writer : IDisposable
        {
            private readonly BinaryWriter writer;
            public long Count { get; private set; }
            public Writer(string path) { writer = new BinaryWriter(new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read, 65536), new UTF8Encoding(false)); }
            public void Add(params string[] row) { writer.Write(row.Length); foreach (string s in row) writer.Write(s ?? ""); Count++; }
            public void Dispose() { writer.Dispose(); }
        }
        public static string[] Next(BinaryReader reader)
        {
            if (reader.BaseStream.Position == reader.BaseStream.Length) return null;
            int n = reader.ReadInt32(); if (n < 0 || n > 10000) throw new InvalidDataException("临时数据记录损坏");
            string[] row = new string[n]; for (int i = 0; i < n; i++) row[i] = reader.ReadString(); return row;
        }
        public static IEnumerable<string[]> Read(string path)
        {
            using (BinaryReader r = new BinaryReader(new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536), Encoding.UTF8))
            { string[] row; while ((row = Next(r)) != null) yield return row; }
        }
        internal static long Estimate(string[] row) { long n = 64 + row.Length * 24L; foreach (string s in row) n += (s ?? "").Length * 2L; return n; }
        internal static string Sort(string path, string directory, Comparison<string[]> comparison, long budgetBytes, CancellationToken token)
        {
            List<string> runs = new List<string>(); List<string[]> buffer = new List<string[]>(); long bytes = 0;
            foreach (string[] row in Read(path))
            {
                token.ThrowIfCancellationRequested(); buffer.Add(row); bytes += Estimate(row);
                if (bytes >= Math.Max(1048576, budgetBytes)) { runs.Add(WriteRun(buffer, directory, comparison, token)); buffer.Clear(); bytes = 0; }
            }
            if (buffer.Count > 0 || runs.Count == 0) runs.Add(WriteRun(buffer, directory, comparison, token));
            while (runs.Count > 1)
            {
                List<string> next = new List<string>();
                for (int i = 0; i < runs.Count; i += 32)
                {
                    List<string> batch = runs.GetRange(i, Math.Min(32, runs.Count-i));
                    string merged = Path.Combine(directory, "sort-"+Guid.NewGuid().ToString("N")+".rows");
                    Merge(batch, merged, comparison, token); next.Add(merged);
                    foreach (string run in batch) File.Delete(run);
                }
                runs = next;
            }
            return runs[0];
        }
        private static string WriteRun(List<string[]> rows, string directory, Comparison<string[]> cmp, CancellationToken token)
        {
            rows.Sort(cmp); token.ThrowIfCancellationRequested(); string path=Path.Combine(directory,"sort-"+Guid.NewGuid().ToString("N")+".rows");
            using (Writer w=new Writer(path)) foreach(string[] row in rows) { token.ThrowIfCancellationRequested(); w.Add(row); } return path;
        }
        private static void Merge(List<string> runs,string output,Comparison<string[]> cmp,CancellationToken token)
        {
            List<BinaryReader> readers=new List<BinaryReader>(); List<string[]> heads=new List<string[]>();
            try
            {
                foreach(string run in runs) { var r=new BinaryReader(File.OpenRead(run),Encoding.UTF8); readers.Add(r); heads.Add(Next(r)); }
                using(Writer w=new Writer(output)) while(true)
                {
                    token.ThrowIfCancellationRequested(); int min=-1;
                    for(int i=0;i<heads.Count;i++) if(heads[i]!=null && (min<0 || cmp(heads[i],heads[min])<0)) min=i;
                    if(min<0) break; w.Add(heads[min]); heads[min]=Next(readers[min]);
                }
            } finally { foreach(var r in readers) r.Dispose(); }
        }
    }
    public sealed class ResultPager : IDisposable
    {
        private readonly FileStream stream;
        private readonly BinaryReader reader;
        private readonly List<long> checkpoints = new List<long>();
        public long Count { get; private set; }
        public ResultPager(string path)
        {
            stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite,65536); reader=new BinaryReader(stream,Encoding.UTF8);
            string[] row; while(stream.Position<stream.Length) { if(Count%256==0) checkpoints.Add(stream.Position); row=DiskRows.Next(reader); if(row==null)break; Count++; }
        }
        public string[][] GetPage(int page,int pageSize)
        {
            if(page<0 || pageSize<1 || pageSize>1000) throw new ArgumentOutOfRangeException("page");
            long start=(long)page*pageSize; if(start>=Count) return new string[0][];
            lock(stream) { stream.Position=checkpoints[(int)(start/256)]; for(long i=start/256*256;i<start;i++)DiskRows.Next(reader);
                List<string[]> rows=new List<string[]>(); for(int i=0;i<pageSize;i++){var row=DiskRows.Next(reader);if(row==null)break;rows.Add(row);} return rows.ToArray(); }
        }
        public void Dispose(){reader.Dispose();}
    }
}
