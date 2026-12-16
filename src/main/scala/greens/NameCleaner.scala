package greens

import purecsv.unsafe._

import java.io.{BufferedWriter, FileWriter, PrintWriter}
import scala.annotation.tailrec

case class ElectoralRollEntry(
   electoral_roll_number: String,
   road: String,
   flat_floor_detail: String,
   house_number: String,
   name: String,
   letter_code: String,
   voted: String,
   eligible: String,
   notes: String,
   year: String,
   election: String,
   likelihood_of_voting_green: String,
   house_or_flat: String,
   polling_district: String,
   usual_vote_party: String
) {
  def removed: Boolean = Set("Elector Removed", "Elector Remeved", "ElecterRemeved", "Electer Removed", "Elector Removed .").contains(name)
  def keep: Boolean = this.electoral_roll_number != "DELETE"
  def didVote = !this.voted.isEmpty && this.voted == "1"
}


object NameCleaner extends App {

  private val namePattern = "([A-Za-z'-]+(?: [A-Za-z'-]+)*, [A-Za-z'-]+(?: [A-Za-z'-]+)*)".r.pattern
  val isValid = "((?:Ma?c[A-Z]|[A-Z](?:'[A-Z])?)[a-z'-]+(?:[ -](?:Ma?c[A-Z]|[A-Z](?:'[A-Z])?)[a-z'-]*)*, (?:Ma?c[A-Z]|[A-Z](?:'[A-Z])?)[a-z'-]+(?:[ -](?:Ma?c[A-Z]|[A-Z](?:'[A-Z])?)[a-z'-]*)*)".r.pattern


  for {
    (pollingDistrict, sections, pages) <- List(("stb", 2, 2), ("std", 1, 3))
    section <- (1 to sections)
    page <- (1 to pages)
  } yield {
    val regPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/$pollingDistrict-$section-$page.csv"
    val outPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/$pollingDistrict-$section-$page-clean.csv"

    println(s"Reading $regPath")
    println(s"Writing $outPath")

    val voters = CSVReader[ElectoralRollEntry].readCSVFromFileName(regPath)
    val cleaned = voters.filter { v => v.keep }
      .map {
        voter =>
          if (voter.removed) voter
          else {
            println(s"${voter.electoral_roll_number}|${voter.name}")
            val name = voter.name
            val deCommad = name.replace(",,", ",").replace(";", ",").replace(".", ",")
            val commered = insertComma(deCommad)
            val rawSplit = commered.split(",").toList
            val spaced = rawSplit.lastOption match {
              case Some(s) if s.startsWith(" ") => commered
              case _ => s"${rawSplit(0)}, ${rawSplit(1)}"
            }
            cleanVoter(voter.copy(name = spaced))
          }
      }

    val writer = new PrintWriter(new BufferedWriter(new FileWriter(outPath)))
    cleaned.foreach { v => writer.println(v.toCSV()) }
    writer.flush()
    writer.close()
  }

  def cleanVoter(voter: ElectoralRollEntry): ElectoralRollEntry = {

     if (voter.name.startsWith("G-")) {
       voter.copy(name = voter.name.takeRight(voter.name.length-2), letter_code = "G")
     }
     else if(isValid.matcher(voter.name).matches()) voter
     else {
        val (head, namePart) = (voter.name.headOption, voter.name.tail)
        val cleanedName = recursiveClean(namePart, voter.name)
        head match {
          case(Some('G')) => voter.copy(name = cleanedName, letter_code = "G")
          case _ => voter.copy(name = cleanedName)
        }
     }
  }

  def recursiveClean(partName: String, original: String): String = {
    if(partName.isEmpty) original
    else {
      if(isValid.matcher(partName).matches()) partName
      else recursiveClean(partName.tail, original)
    }
  }

  @tailrec
  def insertComma(name: String, acc: StringBuffer = new StringBuffer()): String = {

    if(name.contains(",")) name
    else if (acc.toString.isEmpty) insertComma(name.tail, acc.append(s"${name.head}"))
    else {
      name.head match {
        case ch if ch.isSpaceChar =>
          acc.append(s", ${name.tail}")
          acc.toString.trim
        case ch if ch.isUpper =>
          acc.append(s", $ch${name.tail}")
          acc.toString
        case _ => insertComma(name.tail, acc.append(name.head))
      }
    }
  }
}

object NameCleanerTwo extends App {

   for {
     (pollingDistrict, sections, pages) <- List(("stb", 2, 2), ("std", 1, 3))
     section <- (1 to sections)
     page <- (1 to pages)
   } yield {
     println(s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/${pollingDistrict}-$section-$page.csv")
   }
}

object NameCleanerThree extends App {

  val unmarkedPath = s"${System.getProperty("user.home")}/registry_parsing/south_full.csv"
  println("Updating names")
  val updatedVoter = CSVReader[RegisterVoter].readCSVFromFileName(unmarkedPath, delimiter = ';')
    .map { registerVoter =>
      val cleanedName = insertComma(registerVoter.electorName)
      registerVoter.copy(electorName = cleanedName)
    }

  println("Done. Writing")
  val writer = new PrintWriter(new BufferedWriter(new FileWriter(unmarkedPath)))
  writer.println("electorNumberPrefix;electorNumber;electorNumberSuffix;electorMarkers;electorDOB;electorName;postCode;address1;address2;address3;address4;address5;address6")
  updatedVoter.foreach { v => writer.println(v.toCSV(sep = ";")) }
  writer.flush()
  writer.close()
  print("Done")


  @tailrec
  def insertComma(name: String, acc: StringBuffer = new StringBuffer()): String = {

    if(name.contains(",")) name
    else if (acc.toString.isEmpty) insertComma(name.tail, acc.append(s"${name.head}"))
    else {
      name.head match {
        case ch if ch.isSpaceChar =>
          acc.append(s", ${name.tail}")
          acc.toString
        case ch if ch.isUpper =>
          acc.append(s", $ch${name.tail}")
          acc.toString
        case _ => insertComma(name.tail, acc.append(name.head))
      }
    }
  }
}