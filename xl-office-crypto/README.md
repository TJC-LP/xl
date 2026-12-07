# Password-protected XLSB workbooks

`com.tjclp.xl.io.OfficeCrypto` reads password-based Office Agile and Standard AES packages. It writes Agile AES-256/CBC packages with SHA-512, fresh salt, and an authenticated payload. It uses the native XL workbook reader and writer inside the encrypted container.

The `com.tjclp::xl` aggregate includes this module. Applications using the individual artifacts can depend on `com.tjclp::xl-office-crypto` to add password support. It uses the POIFS and encryption implementations from Apache POI core.

```scala
import cats.effect.IO
import java.nio.file.Path
import com.tjclp.xl.io.OfficeCrypto

def copyProtected(source: Path, target: Path, inputPassword: Array[Char], outputPassword: Array[Char]) =
  OfficeCrypto.readXlsb[IO](source, inputPassword).flatMap {
    case Left(error) => IO.pure(Left(error))
    case Right(book) => OfficeCrypto.writeXlsb[IO](book, target, outputPassword)
  }
```

For row streams, `OfficeCrypto.decryptedPackage[IO](path, password).use` supplies a temporary authenticated ZIP path inside an `XLResult`. It copies decrypted bytes directly to disk and deletes the file on release. Streaming writers can protect their finished ZIP with `OfficeCrypto.encryptPackage[IO](plain, target, password)`.

Both operations take passwords explicitly. Supply the character arrays when executing the effect and clear them when the application has finished using them. The source-backed workbook retains the decrypted XLSB package in memory so later edits and saves can preserve its contents after the input file has moved. The `ReaderConfig` supplied to `readXlsb` bounds the decrypted ZIP size and workbook decoding. The unprotected workbook writer produces an ordinary XLSB. Use `OfficeCrypto.writeXlsb` for a protected destination.

Agile reads verify the encrypted package HMAC before parsing its workbook. Standard reads check the password verifier. For older consumers, pass `OfficeCrypto.Protection.StandardAes128` to the four-argument writer or package encryption method. Writes stage their output and replace the target atomically on supporting file systems. The effect brackets temporary plaintext files and removes them when the operation returns.
