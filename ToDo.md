* Better documentation (Wiki)
* Test in other .NET versions
* Further testing of styling
* Spell checking (code documentation and string outputs of code)
* Implementation of SharedStrings table to reduce the size of generated excel files
* Adding more features like:
  * <strike>Joining of cells</strike> (OK, v1.2.0)
  * <strike>Autofilter</strike> (OK, v1.3.0)
  * <strike>Hidden cells</strike> (OK, v1.3.0)
  * Selection of cells
  * Color of worksheet tab
  * Data validation
  * ...
* Consideration: Change numeric types from int, double and float to int, double and <b>long</b> (float is already covered by double, but long has a higher range than int)
* Changing of the (intermediate) string based XML generation approach to a pure document/XML object approach
* Keeping library in sync with [PicoXLSX4j (Java)](https://github.com/rabanti-github/PicoXLSX4j)
* Backport of [PicoXLSX4j Packer class](https://github.com/rabanti-github/PicoXLSX4j/blob/master/src/picoxlsx4j/lowLevel/Packer.java) to provide Windows RT compatibility (System.IO.Compression may be included in WinRT / WindowsPhone?)
* Reconsider the usage of zero-based cell addresses. Maybe one-based is more logical for the user (?)