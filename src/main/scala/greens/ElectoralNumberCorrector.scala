package greens

import scala.io.Source
import scala.util.Try

case class RawElector(rawElectoralNumber: Int,  rawElectorData: List[String]) {
  lazy val isMultiHouse: Boolean = rawElectorData.headOption.exists(_.contains("/"))
  lazy val nextTarget = rawElectoralNumber + 1
  lazy val houseNumber = Try{rawElectorData(3)}.toOption.getOrElse("")

  private def isSequentiallyCorrect(previousElector: RawElector): Boolean = {
    val previousElectorNumber = previousElector.rawElectoralNumber
    rawElectoralNumber > previousElectorNumber && (rawElectoralNumber - previousElectorNumber) < 3
  }


  def withCleanRollNumber(previousElector: RawElector): RawElector = {

    val (rollNumber, rollNumberS) =  splitRawRoleNumber(rawElectorData.head) match {
        case Left(_) =>
          (previousElector.nextTarget, s"${previousElector.nextTarget}")
        case Right ((_, occupant)) => (previousElector.rawElectoralNumber, s"${previousElector.rawElectoralNumber}/$occupant")
      }

    this.copy(rawElectoralNumber = rollNumber, rawElectorData = rollNumberS :: rawElectorData.tail )
  }

  private def splitRawRoleNumber(rawRoleNumber: String): Either[String, (String, String)] = {

    val index = rawRoleNumber.indexOf("/")
    if(index > 0) Right((rawRoleNumber.take(index), rawRoleNumber.substring(index + 1)))
    else Left(rawRoleNumber)
  }

/*  def updateWithCorrectedRollNumber(numberOfPreviousElector: Int): RawElector = {
    val (correctedRollNumber, correctedRollNumberString) = correctRollNumber(numberOfPreviousElector)
    RawElector(correctedRollNumber, correctedRollNumberString :: rawElectorData.tail)
  }*/
}

object ElectoralNumberCorrector extends App {

  val regPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/stb-1-1.csv"

  val lines = Source.fromFile(regPath).getLines().toList

  def rewriteRoleNumbers(rawElectors: List[RawElector], maybeLastElector: Option[RawElector] = None, acc: List[String] = List.empty): List[String] = {

    rawElectors match {
      case Nil => acc.reverse
      case head :: tail =>
        val clean = maybeLastElector.map {
          lastElector =>
            head.withCleanRollNumber(lastElector)
        }.getOrElse(head)
        rewriteRoleNumbers(tail, Some(clean), clean.rawElectorData.mkString(",") :: acc)
    }
  }

  val rawElectors = lines.flatMap { rawElector =>
    Try {
      val splitLane = rawElector.split(",").toList
      RawElector(splitLane(0).takeWhile{ c => c.isDigit}.toInt, splitLane)
    }.toOption
  }

  println(s"Raw Records ${lines.size}")
  println(s"With Role Numbers ${rawElectors.size}")

  private val cleanElectors: List[String] = rewriteRoleNumbers(rawElectors)
  println(s"Clean Numbers ${cleanElectors.size}")
/*  rawElectors.zip(cleanElectors) foreach {
    case(raw, clean) =>
      println(s"${raw.rawElectorData.mkString(",")}")
      println(s"${clean}")
      println(s"======")

  }*///

  val ss = rawElectors.count{ raw => raw.houseNumber.isEmpty }
  println(s"Missing numbers: ${ss}")

  /*println(lines.take(2))
  println(rawElectors.headOption)

  val cleanElectors = rewriteRoleNumbers(rawElectors)
  (0 to rawElectors.size).foreach {
    index =>
      println(rawElectors(index).rawElectorData.mkString(","))
      println(cleanElectors(index))
      println("++++")
  }*/
  /*
    Files.write(Paths.get(regPath), cleanElectors.asJava)
  */
}
