namespace WordHost

open System
open System.IO
open System.Security.Cryptography

/// 文件指纹：路径、mtime、SHA256 与字节数；复用前先核 mtime，对不上就重读。
type Fingerprint =
    { Path: string
      MtimeUtc: string
      Sha256: string
      Bytes: int64 }

    /// 从路径取指纹：mtime、SHA256 与字节数。
    static member ofPath (path: string) : Fingerprint =
        use stream = File.OpenRead path
        use sha = SHA256.Create()
        let hash = sha.ComputeHash stream
        let hex = hash |> Array.map (fun b -> b.ToString "x2") |> String.concat ""

        { Path = Path.GetFullPath path
          MtimeUtc = File.GetLastWriteTimeUtc(path).ToString("o")
          Sha256 = hex
          Bytes = (FileInfo path).Length }
