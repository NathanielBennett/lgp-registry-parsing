

val l = "Wood, Patrick"

l.split(",") match {
  case List(first, last) => Right(first, last)
  case _ => Left(l)
}



