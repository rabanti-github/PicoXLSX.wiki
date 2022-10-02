* Better documentation (Wiki) &rarr; <b>[API-Documentation](https://rabanti-github.github.io/PicoXLSX/)</b> provided.<br>
* <strike>Test in other .NET versions</strike>
* <strike>Upgrade to .NET 4.6 (currently 4.5; just a formal change as already running on 4.6 platform)</strike> (OK, v1.5.0)
* <strike>Further testing of styling</strike> (See NanoXLSX)
* Spell checking (code documentation and string outputs of code)
* <strike>Implementation of SharedStrings table to reduce the size of generated excel files</strike> (OK, v1.5.0)
* Adding more features like:
  * <strike>Joining of cells</strike> (OK, v1.2.0)
  * <strike>Autofilter</strike> (OK, v1.3.0)
  * <strike>Hidden cells</strike> (OK, v1.3.0)
  * <strike>Selection of cells</strike> (OK, v1.4.0)
  * Color of worksheet tab
  * Data validation
  * ...
* <strike>Consideration: Change numeric types from int, double and float to int, double and <b>long</b> (float is already covered by double, but long has a higher range than int)</strike> (OK, v1.5.0; added long)
* Changing of the (intermediate) string based XML generation approach to a pure document/XML object approach
* Keeping library in sync with [PicoXLSX4j (Java)](https://github.com/rabanti-github/PicoXLSX4j)
* Backport of [PicoXLSX4j Packer class](https://github.com/rabanti-github/PicoXLSX4j/blob/master/src/picoxlsx4j/lowLevel/Packer.java) to provide <strike>Windows RT compatibility (System.IO.Compression may be included in WinRT / WindowsPhone?)</strike> compatibility with .net Core (or Mono
?)
* Reconsider the usage of zero-based cell addresses. Maybe one-based is more logical for the user/developer (?)