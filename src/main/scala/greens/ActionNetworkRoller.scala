package greens

import scala.io.Source
import scala.sys.SystemProperties
import scala.util.Try

object ActionNetworkRoller extends App{

  val regPath = s"${System.getProperty("user.home")}/Downloads/november.csv"

  val lines = Source.fromFile(regPath).getLines().toList

  println(lines.head)
  lines.flatMap {
     line =>
        val fields = line.split(",").toList
        Try(fields(4)).map { ward => (ward, line) }.toOption
  }.filter { case( ward, _) => ward == "Western"}
   .foreach{ case(_, nenber) => println(nenber.mkString)}
}
