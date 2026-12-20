package greens

import scala.io.Source
import scala.util.Try

object MasterIngester extends App {

  val streetMatcher  = """^(\d+)(-\d+)?\s(.*)$""".r


  val wards = List(
/*
    ("fosse", List(("fsa", 1), ("fsb", 1), ("fsd", 1), ("fsd", 1), ("fse", 1))),
    ("westcotes", List(("wca",2), ("wcb",1), ("wcc",1)))
*/
//    ("knighton", List(("knc", 1)))
     ("stoneygate", List(("stb", 2, 2), ("std", 1, 3)))
  )



  for {
    (ward, pollingDistricts) <- wards
    (pollingDistrict, section, pages) <- pollingDistricts
    page <- (1 to pages)
  } yield {
    println(s"Processing: $ward, district: $pollingDistrict(${section}_${page})")
    val baseArgs = makeArgsList("south", ward, pollingDistrict.toUpperCase, section, page)
    println(s"Base args: $baseArgs")
    println("Parsing")
    val parseRes = os.proc(Seq("python", "python/parse_register_3.py") ++ baseArgs).call()
    parseRes.out.lines().foreach(println)
    println("-----")
    println("Recovering names")
    val recoveryRes = os.proc(Seq("python", "python/name_recovery_2.py") ++ baseArgs).call()
    recoveryRes.out.lines().foreach(println)

   }

  private def makeArgsList(constituency: String, ward: String, pollingDistrict: String, section: Int, page: Int): Seq[String] = {

    val (streets, maxPage) = getStreets(constituency, ward, pollingDistrict, section, page)

    Seq(
        "--polling-district",
        pollingDistrict,
        "--year",
        "2023",
        "--election-type",
        "Local",
        "--ward",
        ward,
        "--constituency",
        constituency,
        "--known-roads",
        streets,
        "--max-page",
        maxPage,
        "--section",
        s"$section",
        "--page",
        s"$page"
      )
  }

  private def getStreets(constituency: String, ward: String, pollingDistrict: String, section: Int, page: Int) : (String, String) = {
      val path = s"marked/$constituency/$ward/streets/$pollingDistrict-$section-$page.txt"
      println(s"Reading streats from: $path")
      val lines = Source.fromResource(path).getLines().toList
      val maxPage = lines.lastOption.flatMap { line =>
        Try {
          val streetMatcher(from, to, street) = line
          Option(to).map{ t => Math.abs(t.toInt).toString }.getOrElse(from)
       }.toOption
      }.getOrElse("-1")


      val streets = lines.flatMap { line => Try {
          val streetMatcher(from, to, street) = line
          street.trim
        }.toOption
      }.mkString(",")
0
    (streets, maxPage)
  }
}
