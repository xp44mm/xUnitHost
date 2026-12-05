namespace WordHost

/// 文件指纹：路径、mtime、SHA256 与字节数；复用前先核 mtime，对不上就重读。
type Fingerprint =
    {
        Path: string
        MtimeUtc: string
        Sha256: string
        Bytes: int64
    }

    /// 从路径取指纹：mtime、SHA256 与字节数。
    static member ofPath: path: string -> Fingerprint
