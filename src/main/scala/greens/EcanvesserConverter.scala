package greens

import purecsv.unsafe._

import java.io.{BufferedWriter, FileWriter, PrintWriter}
import java.nio.file.{Files, Path, Paths}
import scala.util.{Try, Using}
import scala.jdk.StreamConverters._

case class ECanvasserVoter(
  electoralRollNumber: String,
  firstName: String,
  lastName: String,
  address: String,
  pollingDistrict: String,
  votedInTwentyTheeeLocals: Boolean
)

object ECanvasserVoter {
  def apply(registerVoter: RegisterVoter): Option[ECanvasserVoter] = {

    Try {
      val (first, last) = registerVoter.electorName.split(",") match {
        case Array(first, last) => (first, last)
      }

      val address = if (registerVoter.address4.contains("Leicester"))
        s"${registerVoter.address1.trim} ${registerVoter.address2.trim} ${registerVoter.address3.trim} ${registerVoter.postCode.trim}"
      else
        s"${registerVoter.address1.trim} ${registerVoter.address2.trim} ${registerVoter.postCode.trim}"

      val electoralRollNumber = registerVoter.electorNumberSuffix.trim match {
        case "0" => registerVoter.electorNumber
        case suffix => s"${registerVoter.electorNumber}/${registerVoter.electorNumberSuffix}"
      }

      ECanvasserVoter(
        electoralRollNumber = electoralRollNumber,
        firstName = first,
        lastName = last,
        address = address,
        pollingDistrict = registerVoter.electorNumberPrefix,
        votedInTwentyTheeeLocals = registerVoter.votedTwentyThree.getOrElse(false)
      )
    }.toOption
  }
}



object EcanvesserConverter extends App {

  def listFiles(dir: String): List[(String, List[Path])] = {
    Using.resource(Files.list(Paths.get(dir))) {
      stream => stream.filter(Files.isRegularFile(_)).toScala(List) }
      .map { file =>
         val pollingDistrict = file.getFileName.toString.take(3)
         println(s"District: $pollingDistrict")
        (pollingDistrict, file)
      }
      .groupBy{ case (pollingDistrict, _) => pollingDistrict }
      .toList
      .map { case(pollingDistrict, pairedFiles) => (pollingDistrict, pairedFiles.map{case(_, file) => file })}
  }


  def voterList(path: String): List[(String, List[RegisterVoter])] = {
    listFiles(path).map {
      case(pollingDistrict, files) =>
        (pollingDistrict, files.flatMap { path =>
          CSVReader[RegisterVoter].readCSVFromFileName(path.toString, delimiter = ',')
        } )
    }
  }

  //Helperr Check the mark names are all usable
  def nameChacker(voters: List[(String, List[RegisterVoter])]): Unit = {
    voters.foreach {
      case (pollingDistrict, votersForDistrict) =>
        println(s"Dist: $pollingDistrict Voters ${votersForDistrict.size}")
        val invalidNames = votersForDistrict.map {
          voter =>
            voter.electorName.split(",").toList match {
              case List(first, last) => Right(first, last)
              case _ => Left(voter.electorName)
            }
        }
        println(s"Invalid ${invalidNames.count(_.isLeft)}")
    }
  }



  val path = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/clean/augmented/"
  val voters = voterList(path)
  // Write one file for ecanvalsser

  val allECanverserVoters = voters.flatMap{case(_, voters) => voters}
    .flatMap{ registeredVoter => ECanvasserVoter(registeredVoter) }


  val eCanvesserCsvHeaders = classOf[ECanvasserVoter].getDeclaredFields.map(_.getName).toList.mkString(",")
  val registerCsvHeaders = classOf[RegisterVoter].getDeclaredFields.map(_.getName).toList.mkString(",")
  val ecanvasserPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/export/ecanvesser.csv"

  val writer = new PrintWriter(new BufferedWriter(new FileWriter(ecanvasserPath)))
  writer.println(eCanvesserCsvHeaders)
  allECanverserVoters.foreach{voter => writer.println(voter.toCSV())}
  writer.flush()
  writer.close()

  //write the augmented data for each ward
  voters.foreach{
    case(pollingDistrict, votersForDistrict) =>
      println(s"Writing ${pollingDistrict}")
      val districtPath = s"${System.getProperty("user.home")}/marked/south/stoneygate/2023/export/${pollingDistrict}_augmented.csv"
      val writer = new PrintWriter(new BufferedWriter(new FileWriter(districtPath)))
      writer.println(registerCsvHeaders)
      votersForDistrict.foreach{voter => writer.println(voter.toCSV())}
      writer.flush()
      writer.close()
  }

}
