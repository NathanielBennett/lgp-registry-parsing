package greens

import scala.io.Source

object StreetRewriter extends App {


  private val fileName = s"${System.getProperty("user.dir")}/streets.txt"
  val rawStreets = Source.fromFile(fileName).getLines().toList.tail

  val pages = rawStreets.takeWhile(s => s != "Street")
  val streets = rawStreets.reverse.takeWhile(s => s != "Street").reverse

  val formattedSts = pages.zip(streets).foldLeft(new StringBuffer()) {
    case(sb, (page, street)) =>sb.append(s"$page\t\t$street\n")
  }

  os.write.over(os.pwd / "streets.txt", formattedSts.toString.trim)

  println(s"FF: ${os.pwd}")

}
