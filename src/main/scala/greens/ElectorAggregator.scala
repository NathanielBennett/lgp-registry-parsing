package greens

import purecsv.unsafe._

import java.io.{BufferedWriter, FileWriter, PrintWriter}
import scala.io.StdIn.readLine
import scala.util.matching.Regex

case class RegisterVoter(
  electorNumberPrefix: String,
  electorNumber: String,
  electorNumberSuffix: String,
  electorMarkers: String,
  electorDOB: String,
  electorName: String,
  postCode: String,
  address1: String,
  address2: String,
  address3: String,
  address4: String,
  address5: String,
  address6: String,
  onTwentyThreeRegister: Option[Boolean] = None,
  votedTwentyThree: Option[Boolean] = None,
  removedOnPublicRegister: Option[Boolean] = None
)

trait FlatAddressKeyMappers {

  //  val albanyMatcher = """^The Albany 240-242 London Road Flat (\d+)""".r.pattern
  val albanyMatcher = """^Flat (\d+) The Albany 240-242 London Road""".r.pattern
  //val parkMatcher = """^188 London Road Flat (\d+) The Park""".r.pattern
  val parkMatcher = """^Flat (\d+) The Park 188 London Road""".r.pattern

  val stJamesCourtMatcher = """Flat (\d+) St James Court \(15\) St James Road""".r.pattern

  val stanleyCourtMatcher = """Flat (\d+) Stanley Court Stanley Road""".r.pattern

  private def defaultFlatAddress(markedVoter: ElectoralRollEntry): String =
    s"${markedVoter.flat_floor_detail.trim} ${markedVoter.house_number.trim} ${markedVoter.road.trim}".trim

  def londonRoadMarkedFatKey(markedVoter: ElectoralRollEntry): String = {
    val streetAddress = s"${markedVoter.flat_floor_detail} ${markedVoter.house_number} ${markedVoter.road.trim}".trim
    val houseNumber = s"${markedVoter.house_number} ${markedVoter.road.trim}"

    val albany = albanyMatcher.matcher(streetAddress)
    lazy val thePark = parkMatcher.matcher(streetAddress)
    if(albany.matches()) {
      println(s"Albany")
      s"Flat ${albany.group(1)} The Albany 240-242 London Road"
    } else if (thePark.matches()) {
      println(s"Park")
      s"Flat ${thePark.group(1)} The Park 188 London Road Leicester"
    }
    else {
      println(s"Address $streetAddress")
      streetAddress
    }
  }

  def stJamesTerraceMapper(markedVoter: ElectoralRollEntry): String = {
    if(markedVoter.flat_floor_detail.contains("Church Hall")) "Church Hall Flat St James Terrace"
    else defaultFlatAddress(markedVoter)
  }

  def stanleyRoadMapper(markedVoter: ElectoralRollEntry): String = {
    val default = defaultFlatAddress(markedVoter)
    val stanleyCourt = stanleyCourtMatcher.matcher(default)
    if(stanleyCourt.matches()) {
      println("Stanley!")
      s"Flat ${stanleyCourt.group(1)} Stanley Court 5 Stanley Road"
    } else default

  }

  def stJamesRoadMapper(markedVoter: ElectoralRollEntry): String = {

    val default = defaultFlatAddress(markedVoter)
    lazy val stJames = stJamesCourtMatcher.matcher(default)

    if (markedVoter.house_number.contains("3 to 5")) {
      println("3 to 5")
      "3-5 St James Road"
    } else if(stJames.matches()) {
      println("St James Court")
      s"Flat ${stJames.group(1)} St. James Court 15 St James Road"
    }
    else default
  }
}

object ElectorAggregator extends App with FlatAddressKeyMappers {

  val csvFieldNames = classOf[RegisterVoter].getDeclaredFields.map(_.getName).toList.mkString(",")

  val pollingDestricts = Set("STB", "STD")

  val street = "Staveley Road"


  def londonRoodFilter(registerVoter: RegisterVoter): Boolean = {
    !registerVoter.address1.contains("Scholars Walk") && registerVoter.address1.contains(street) || registerVoter.address2.contains(street)
  }

  val (singleAddressRaw, multiAddressRaw) = currentVoters(street)

  val markedHouses = markedVoters(
    street,
    voter => voter.flat_floor_detail.isEmpty,
    v => s"${v.house_number.trim} ${v.road.trim}")

  val markedFlats = markedVoters(
    street,
    voter => !voter.flat_floor_detail.isEmpty,
    markedVoter => s"${markedVoter.flat_floor_detail.trim} ${markedVoter.house_number.trim} ${markedVoter.road.trim}".trim

  )


  def unMarkedFlatKey(registerVoter: RegisterVoter): String = {
    if(registerVoter.address1.contains("Flat") || registerVoter.address1.contains("New Close")) s"${registerVoter.address1.trim} ${registerVoter.address2.trim}"
    else s"${registerVoter.address1.trim}"
  }

  val flatVoters = processVoter(multiAddressRaw, markedFlats, unMarkedFlatKey)
  println("processed flats")

  val houseVoters = processVoter(singleAddressRaw, markedHouses, rv => rv.address1.trim)
  println("processed housed")


  println(s"House voter: ${houseVoters.size} Flat voters: ${flatVoters.size}")

  writeAugmentedVoters(houseVoters ++ flatVoters, "std", street.replace(" ", "").toLowerCase )

  println("Done!")

  def processVoter(
    registeredVoters: List[RegisterVoter],
    markedVoters: Map[String, List[ElectoralRollEntry]],
    markedRegisterKey: RegisterVoter => String ): List[RegisterVoter] = {

    def updatedRegisteredVoterWithVotingRecord(registerVoter: RegisterVoter, markedVoter: ElectoralRollEntry): RegisterVoter =
      registerVoter.copy(votedTwentyThree = Some(markedVoter.didVote), onTwentyThreeRegister = Some(true) )

    def updatedRegisteredVoterWithVotingRecordAndName(correctedName: String,registerVoter: RegisterVoter, markedVoter: ElectoralRollEntry): RegisterVoter =
      registerVoter.copy(electorName = correctedName, votedTwentyThree = Some(markedVoter.didVote), onTwentyThreeRegister = Some(true) )

    def handleUnfoundMarkedVoter(registerVoter: RegisterVoter): RegisterVoter =
      registerVoter.copy(votedTwentyThree = Some(false), onTwentyThreeRegister = Some(false) )
    registeredVoters
      .map {
        case rv =>
          val key = markedRegisterKey(rv)
          println(s"Looking up*${rv.electorName.trim}| at address |*${key}*")
          markedVoters.get(key) match {
            case Some(markedVotersForAddress) =>
             markedVotersForAddress.find { mv => mv.name.trim == rv.electorName.trim } match {
                case Some(markedVoterWithName) =>
                  println(s"Found: ${markedVoterWithName.name}")
                  updatedRegisteredVoterWithVotingRecord(rv, markedVoterWithName)
                case None =>
                  val currentVoters = markedVotersForAddress.zipWithIndex
                  currentVoters.foreach { case (voter, index) => println(s"($index)${voter.name.trim}") }
                  readLine().toIntOption match {
                    case Some(index) if index == -1 =>
                      println("Only potentially matching voter at address is moved from the marked registry")
                      rv.copy(removedOnPublicRegister = Some(true))
                    case Some(index) =>7
                      currentVoters
                        .find{ case(_, voterIndex) => voterIndex == index }
                        .map{ case(selectedVoter, _) =>
                          println(s"Selected ${selectedVoter.name}")
                          updatedRegisteredVoterWithVotingRecord(rv, selectedVoter)
                        }.getOrElse {
                          println("Marking as not on 2023 Reg")
                          handleUnfoundMarkedVoter(rv)
                        }
                    case _ =>
                      println("No matching marked entry")
                      handleUnfoundMarkedVoter(rv)
                  }
                }
            case None =>
              println("No marked Entry")
              rv.copy(onTwentyThreeRegister = Some(false), votedTwentyThree = Some(false))
          }
      }
  }

  def currentVoters(
    street: String,
    baseFilter: RegisterVoter => Boolean = (rv: RegisterVoter) => rv.address1.contains(street) || rv.address2.contains(street)
  ): (List[RegisterVoter], List[RegisterVoter]) = {

    val unmarkedPath = s"${System.getProperty("user.home")}/registry_parsing/south_full.csv"

    CSVReader[RegisterVoter].readCSVFromFileName(unmarkedPath, delimiter = ';')
      .filter{ rv => pollingDestricts.contains(rv.electorNumberPrefix) }
      .filter{ rv => baseFilter(rv) }
      .partition{ rv => rv.address1.contains(street) }
  }

  def markedVoters(
    street: String,
    flatFloorFilter: ElectoralRollEntry => Boolean,
    key: ElectoralRollEntry => String ) : Map[String, List[ElectoralRollEntry]]= {
    val markedPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/std-1-3-clean.csv"
    val voters = CSVReader[ElectoralRollEntry].readCSVFromFileName(markedPath)

    val vList =voters
      .filter{ v => v.road == street && flatFloorFilter(v) }
     vList
      .map{ v =>
        val houseKey = key(v)
        (houseKey, v)
      }
      .groupBy{ case(address, _) => address}
      .map{ case(address, voters) =>
        val flattenedVoters = voters.map{case(_, voter) => voter }
        (address, flattenedVoters)
      }
  }

  def writeAugmentedVoters(voters: List[RegisterVoter], pollingDistrict: String, street: String): Unit = {

    val markedPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/augmented/${pollingDistrict}-${street}.csv"
    val writer = new PrintWriter(new BufferedWriter(new FileWriter(markedPath)))
    writer.println(csvFieldNames)
    voters.foreach{voter => writer.println(voter.toCSV())}
    writer.flush()
    writer.close()

  }

}



object Inputtester extends App {

  val numberedDFlat = "^\\d+\\S? Abingdon".r.pattern

  val markedPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/stb-2-1-clean.csv"
  val voters = CSVReader[ElectoralRollEntry].readCSVFromFileName(markedPath)

  val roads = voters.map{ v => v.road }.distinct

  println(roads)
  println("======= MARJKED")
  val rawVoters = voters
    .filter{ v => v.road == "Abingdon Road" && !v.flat_floor_detail.isEmpty}

  rawVoters.foreach(v => println(s"${v.flat_floor_detail.trim}"))

  println(s"+${rawVoters.size}+")
  println("++ Unmarked")
  val (_, multiAddressRaw) = currentVoters()
  println(s"Multi: ${multiAddressRaw.size}")
  println("++")

  multiAddressRaw.foreach{
     v => println(s"${v.address1}|${v.address2}")
  }



  def currentVoters(): (List[RegisterVoter], List[RegisterVoter]) = {

    val unmarkedPath = s"${System.getProperty("user.home")}/registry_parsing/south_full.csv"

    CSVReader[RegisterVoter].readCSVFromFileName(unmarkedPath, delimiter = ';')
      .filter{ rv => Set("STB", "STD").contains(rv.electorNumberPrefix) }
      .filter{ rv => rv.address1.contains("Abingdon Road") || rv.address2.contains("Abingdon Road") }
      .partition{ rv => rv.address1.contains("Abingdon Road")
      }
  }
}

object RawCheck extends App {

  val unmarkedPath = s"${System.getProperty("user.home")}/registry_parsing/south_full.csv"

  val markedPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/std-1-3-clean.csv"
  val voters = CSVReader[ElectoralRollEntry].readCSVFromFileName(markedPath)

  val roads = voters.map { v => v.road }.distinct

  println(s"Roads: $roads")

  val raw = CSVReader[RegisterVoter].readCSVFromFileName(unmarkedPath, delimiter = ';')
    .filter { rv => Set("STB", "STD").contains(rv.electorNumberPrefix) }

  val checkedRoads = List(
    "Linton Street",
    "Mervyn Road",
    "Osmaston Road",
    "Normanton Road",
    "Rowsley Street",
    "Sawley Street",
  )

  roads.filterNot{ road => checkedRoads.contains(road) }
     .foreach { road =>
      println(road)
      println(s"=====$road *")
      println()
      raw.filter { rv => rv.address1.contains(road) || rv.address2.contains(road) }
        .foreach { rv => println(s"${rv.address1}|${rv.address2}|${rv.address3}|${rv.electorName}") }
      println("----")

    }
}

object MarkedChecker extends App {

  val m = """(\d+) Ashfield Road Ashfield Court""".r
  val street = "Rowsley Street"
  val numberedDFlat = s"^\\d+\\S? ${Regex.quote(street)}".r.pattern

  val markedPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/std-1-3-clean.csv"
  val voters = CSVReader[ElectoralRollEntry].readCSVFromFileName(markedPath)

  val roads = voters.map{ v => v.road }.distinct

  println(roads)



  voters
    .filter{ v => v.road == street }
    .foreach{ markedVoter =>
        val address = s"|${markedVoter.flat_floor_detail} ${markedVoter.house_number} ${markedVoter.road.trim}".trim
        println(address)
/*
        address match {
          case m(flatNumber) => println(s"*Ashfield Court $flatNumber Ashfield Road")
          case _ => println(s"${v.house_number} ${v.road} (${v.flat_floor_detail})")
        }
*/
    }


  println("+++")
/*
  voters
    .filter{ v => v.road == stree77t && v.flat_floor_detail.isEmpty }
    .foreach { v =>
      val address = s"${v.house_number.trim} ${v.road.trim}"// ${v.flat_floor_detail.trim}"
      println(address)
    }
*/
  /*
  println("FLAT!")
  voters
    .filter{ v => v.road == street && v.flat_floor_detail.isEmpty}
.foreach{ v =>
        val address = s"${v.house_number} ${v.road.trim} ${v.flat_floor_detail}"
        if(numberedDFlat.matcher(address).matches()) println(s"$address Matches")
        else println(s"$address Doesnae Matches(${v.flat_floor_detail})")
    }
  */
  println("++++")
}

object MarkedKeyChecker extends App {



  val check = "St James Court (15) St James Road Flat 2"
  val stJamesCourtMatcher = """St James Court \(15\) St James Road Flat (\d+)""".r.pattern

  val stJames = stJamesCourtMatcher.matcher(check)

  println(s"M: ${stJames.matches()}")

}