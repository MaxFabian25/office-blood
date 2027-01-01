/** The formulas that Excel and the package are asked about: a list of what people write and what stands close to it, and random ones. */
import { ODD, SIGNS } from "./workbook.ts";

/** Formulas in one text: `¦` stands between them, `¶` is a line feed, and `‹ad›` a character that can't be seen. */
const split = (text: string) =>
  text
    .replaceAll("¶", "\n")
    .replace(/‹([0-9a-f]+)›/g, (_, hex: string) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .split("¦");

/** What people write. */
const EVERYDAY = split(
  String.raw`SUM(A1:A9)¦=SUM(A1:A9)¦= SUM( A1 : A9 )¦sum(a1:a9)¦SUM(A:A)¦SUM(1:1)¦SUM($A$1:$A$9,B1,5)¦SUM(A1:A9,,B1)¦A1+B1*2-C1/4^2¦-A1¦+A1¦--(A1>5)¦A1&" "&B1¦A1&", "&TEXT(B1,"dd-mm-yyyy")¦50%¦A1*25%¦1E3+1.5E-3¦A1<>B1¦A1>=B1¦IF(A1="","",A1)¦IF(A1>5,"a","b")¦IF(A1>5,"a",)¦IF(A1>5,,1)¦IF(AND(A1>1,B1<2),"He said ""hi""",FALSE)¦IFERROR(VLOOKUP(A1,'My sheet'!A:C,3,FALSE),"")¦IFERROR(VLOOKUP(A1,'My sheet'!$A$1:$C$99,3,0),0)¦INDEX(A:A,MATCH(B1,C:C,0))¦INDEX(A1:C9,0,2)¦INDEX(A1:C9,,2)¦A1:INDEX(A:A,5)¦SUM(A1:INDEX(A:A,COUNT(A:A)))¦SUM(OFFSET(A1,0,0,COUNTA(A:A),1))¦OFFSET(A1,1,1):C9¦INDIRECT("A"&ROW())¦INDIRECT("'"&A1&"'!B2")¦XLOOKUP(A1,B:B,C:C)¦XLOOKUP(A1,B2:B9,C2:C9,"none",0,1)¦XLOOKUP(1,(A1:A9=B1)*(B1:B9=C1),C1:C9)¦XLOOKUP(A1,Orders[Sum],Orders[Qty],"")¦LET(x,1,x+1)¦LET(a,A1,b,B1,a*b)¦LET(total,SUM(A1:A9),n,COUNT(A1:A9),IF(n=0,0,total/n))¦LET(_x,1,_x)¦LET(rng,A1:A9,FILTER(rng,rng>5,"none"))¦LAMBDA(x,x+1)(2)¦LAMBDA(a,b,a+b)(1,2)¦LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)¦MAP(A1:A9,LAMBDA(v,v*2))¦REDUCE(0,A1:A9,LAMBDA(acc,v,acc+v))¦BYROW(A1:C9,LAMBDA(r_,SUM(r_)))¦BYROW(A1:C9,SUM)¦SCAN(0,A1:A9,LAMBDA(a,b,a+b))¦MAKEARRAY(3,3,LAMBDA(i,j,i*j))¦LET(f,LAMBDA(x,x*2),f(3))¦GROUPBY(A1:A9,B1:B9,SUM)¦PIVOTBY(A1:A9,B1:B9,C1:C9,SUM)¦FILTER(A1:B9,(A1:A9>1)*(B1:B9<3),"")¦SORT(UNIQUE(A1:A9),1,-1)¦SORT(A1:A9,,-1)¦SORTBY(A1:A9,B1:B9,-1,C1:C9,1)¦SEQUENCE(10)¦SEQUENCE(5,,DATE(2024,1,1))¦TEXTSPLIT(A1,",")¦TEXTSPLIT(A1,{",",";"})¦TEXTJOIN(", ",TRUE,A1:A9)¦VSTACK(A1:B2,C1:D2)¦TAKE(SORT(A1:B9),3)¦CHOOSECOLS(A1:C9,1,3)¦A1#¦SUM(A1#)¦COUNTA(Data!A1#)¦@A1:A9¦@A:A¦SUM(Orders[Qty])¦SUM(orders[qty])¦SUM(Orders[[#All],[Qty]])¦SUM(Orders[[#Data],[Qty]:[Total %]])¦Orders[[#Headers],[Qty]]¦Orders[[#Totals],[Qty]]¦Orders[#All]¦Orders[#Headers]¦ROWS(Orders)¦ROWS(Orders[])¦SUM(Orders[Unit price])¦SUM(Orders[[Unit price]:[Qty]])¦SUM(Orders[[Unit price]])¦SUM(Orders[Amount (DKK)])¦SUM(Orders[[Amount (DKK)]])¦SUM(Orders[Pris/stk.])¦SUM(Orders[År])¦SUM(Orders[It''s])¦SUM(Orders[A'#])¦SUMIFS(Orders[Qty],Orders[Sum],A1,Orders[År],">="&2020)¦SUMPRODUCT((Orders[Sum]=A1)*Orders[Qty])¦INDEX(Orders,2,3)¦INDEX(Orders[Qty],MATCH(A1,Orders[Sum],0))¦VLOOKUP(A1,Orders,3,FALSE)¦VLOOKUP(A1,Orders[#All],3,FALSE)¦'My sheet'!A1¦'My sheet'!$A$1:$B$2¦Data!A1+'2024'!B2¦2024!A1¦'It''s'!A1¦SUM(Data:Jan!A1)¦SUM('Data:Jan'!A1:B2)¦SUM('My sheet:Jan'!A1)¦data!a1¦A1*TaxRate¦SUM(Sales.2024)¦COUNTA(Områder)¦Unknown_name¦Unknown.name+1¦MyMacro(A1,2)¦Module1.MyFunc(A1)¦TODAY()¦NOW()-TODAY()¦DATE(YEAR(A1),MONTH(A1)+1,1)¦EOMONTH(A1,0)¦EDATE(A1,-1)¦WEEKNUM(A1,21)¦ISOWEEKNUM(A1)¦WEEKDAY(A1,2)¦NETWORKDAYS(A1,B1,C1:C9)¦WORKDAY(A1,5)¦NETWORKDAYS.INTL(A1,B1,"0000011")¦DATEDIF(A1,B1,"y")¦YEARFRAC(A1,B1,1)¦TEXT(A1,"0.00")¦TEXT(A1,"[h]:mm")¦VALUE(A1)¦ROUND(A1,2)¦ROUNDUP(A1/B1,0)¦MROUND(A1,0.5)¦CEILING(A1,5)¦CEILING.MATH(A1)¦MOD(A1,2)=0¦SUBTOTAL(109,A1:A9)¦AGGREGATE(9,6,A1:A9)¦AGGREGATE(14,6,A1:A9/(B1:B9=C1),1)¦COUNTIF(A1:A9,">5")¦COUNTIFS(A1:A9,">5",B1:B9,"<>")¦COUNTIF(A1:A9,"*"&B1&"*")¦SUMIF(A1:A9,B1,C1:C9)¦AVERAGEIFS(A1:A9,B1:B9,1)¦MAXIFS(A1:A9,B1:B9,1)¦IFS(A1>5,"a",TRUE,"b")¦SWITCH(A1,1,"a",2,"b","c")¦CHOOSE(A1,"a","b","c")¦SUM(IF(A1:A9>5,1,0))¦SUM(--(A1:A9>5))¦SUMPRODUCT(--(A1:A9="x"),B1:B9)¦MAX(IF(A1:A9=B1,C1:C9))¦{1,2,3}¦SUM({1,2;3,4})¦{"a","b";"c","d"}¦{TRUE,FALSE,#N/A}¦VLOOKUP(A1,{1,"a";2,"b"},2)¦INDEX({"mon","tue"},A1)¦{-1,+2}¦TRUE¦TRUE()¦FALSE¦NA()¦#N/A¦#REF!¦SUM(#REF!)¦Data!#REF!¦A1:B9 B2:C5¦SUM((A1:A2,C1:C2))¦LARGE((A1:A2,C1:C2),1)¦RANK(A1,(A1:A9,C1:C9))¦CELL("filename",A1)¦CELL("address")¦ROW()¦ROW(A1:A9)¦ROW(INDIRECT("1:"&A1))¦COLUMN()¦ROWS($A$1:A1)¦SMALL(IF(A1:A9<>"",ROW(A1:A9)),ROWS($1:1))¦TRANSPOSE(A1:C3)¦MMULT(A1:B2,C1:D2)¦FREQUENCY(A1:A9,B1:B3)¦PMT(A1/12,360,-B1)¦NPV(0.1,A1:A9)+A1¦XIRR(A1:A9,B1:B9)¦RATE(10,-100,800)¦FV(0.05/12,60,-100,,1)¦STDEV.S(A1:A9)¦STDEV(A1:A9)¦PERCENTILE.INC(A1:A9,0.9)¦QUARTILE(A1:A9,1)¦NORM.DIST(A1,0,1,TRUE)¦CORREL(A1:A9,B1:B9)¦FORECAST.LINEAR(A1,B1:B9,C1:C9)¦LINEST(A1:A9,B1:B9)¦LEFT(A1,FIND(" ",A1)-1)¦MID(A1,2,LEN(A1))¦SUBSTITUTE(A1,CHAR(10)," ")¦SUBSTITUTE(SUBSTITUTE(A1,".",""),",",".")¦TRIM(CLEAN(A1))¦PROPER(A1)¦REPT("|",A1)¦SEARCH("a",A1)¦REPLACE(A1,1,2,"")¦CONCATENATE(A1,B1)¦CONCAT(A1:B9)¦UNICHAR(9731)¦TEXTBEFORE(A1,"-")¦TEXTAFTER(A1,"-",-1)¦REGEXEXTRACT(A1,"[0-9]+")¦GETPIVOTDATA("Sum of Sales",$A$3,"Region","North")¦GETPIVOTDATA("Sales",Data!$A$3)¦SUM(A1:A9)/SUM(B1:B9)-1¦(A1+B1)*(C1-D1)¦((A1))¦A1=B1¦A1:A9=B1¦NOT(ISBLANK(A1))¦ISNUMBER(SEARCH("x",A1))¦RAND()¦RANDBETWEEN(1,6)¦RANDARRAY(5,1,1,6,TRUE)¦FORMULATEXT(A1)¦SHEET()¦ENCODEURL(A1)¦FILTERXML(A1,"//a")¦SUM(A1:.A9)¦COUNTA(A:.A)¦TRIMRANGE(A:A)¦A1.Price¦Orders[@Qty]¦IF(A1>0,"↑","‹b›")¦"Æøå"&A1¦"😀"¦SUM(Data!A1:A9,'My sheet'!B1:B9)¦SUM(Data!A1:Data!A9)¦_xlfn.SINGLE(A1:A9)¦SUM(A1¦1/3¦.5¦5.¦A1^-1¦-2^2¦A1%%¦"a"="A"¦IF(TRUE,A1:A9,B1:B9)¦SUM(CHOOSE({1,2},A1:A9,B1:B9))¦SUMPRODUCT(SUMIF(A1:A9,{"a","b"},B1:B9))¦SUM(SUMIFS(C:C,A:A,{"x","y"},B:B,">0"))¦LOOKUP(2,1/(A1:A9<>""),A1:A9)¦SUMPRODUCT(1/COUNTIF(A1:A9,A1:A9))¦MIN(IF((A1:A9>0)*(B1:B9="x"),A1:A9))¦FALSE()¦SUM(R1C1)¦Q1+Q2¦FY24+1¦TAX2024*2¦LOG10(A1)¦ATAN2(1,2)¦BIN2DEC("101")¦SUM(Jan!A1:A9)¦A1 + B1 -  C1`,
);
/** Cells, sheets, names, blanks, and the signs between them. */
const CELLS = split(
  String.raw`SUM( A1 , B1 )¦SUM(¶ A1,¶ B1¶)¦IF(A1>1,¶"a",¶"b")¦IF( A1 > 1 , "a" , "b" )¦SUM(A1 :B2)¦SUM(A1: B2)¦SUM(A1 : B2)¦SUM (A1)¦SUM(‹9›A1)¦ SUM(A1)¦SUM(A1) ¦(A1)¦( A1 )¦1.¦0001¦1E+3¦1E-5%¦1e3¦123456789012345678¦0.1+0.2¦--A1¦+-+A1¦2^-1¦A1=-1¦A1>-B1¦A1&-1¦A1=B1=C1¦(A1+B1)%¦+SUM(N:N)¦-(N1)¦""""¦"é"¦"a""b"&"c"¦"a¶b"¦"_x0041_"¦"#N/A"¦"=A1"¦"'"¦"[a]"¦"{1}"¦#DIV/0!¦#VALUE!¦#NAME?¦#NUM!¦#NULL!¦IFERROR(A1,#N/A)¦{1,2}¦{"a";"b"}¦{1,#N/A}¦{TRUE,FALSE}¦{1.5E3}¦SUM({1,2;3,4}*2)¦{"a, b";"c;d"}¦{1}¦INDEX({1,2,3},2)¦'2024'!A1¦'N'!N:N¦N!N1¦N!N:N¦T!T:T¦DAY!DAY1¦DAY!A1¦SUM(DAY!DAY:DAY)¦DAY(DAY!DAY1)¦'My sheet'!$N:$N¦SUM(Jan:Feb!A1)¦SUM('Jan:Feb'!A1)¦SUM(Jan:Feb!A1:B2)¦SUM('Jan:It''s'!A1)¦SUM(N:T!A1)¦SUM(N:T!N:T)¦SUM(N:T!T2)¦SUM(N:DAY!DAY:DAY)¦SUM('N:T'!A:A)¦'It''s'!N:N¦jan!a1¦'my SHEET'!a1¦SUM(Jan!N:N,Feb!N:N)¦Data!A1:B2¦Data!A1:Data!B2¦SUM(Data!A1:INDEX(Data!A:A,3))¦SUM(Data!N:Data!N)¦SUM(Data!A:Data!N)¦SUM(Data!$A:$N)¦Data!1:1¦SUM(Data!5:5)¦SUM('2024'!5:5)¦SUM(2024!5:5)¦TaxRate*N1¦Sales.2024¦Data!Local¦Data!TaxRate¦Local¦MyFn(1)¦MyFn(N1)¦SUM(MyFn(N:N))¦Scale(A1)¦Scale(N:N)¦MAP(A1:A3,MyFn)¦MAP(A1:A3,Scale)¦BYROW(A1:C3,LAMBDA(q,MyFn(SUM(q))))¦Scale¦MyFn¦SUM(Områder)¦OMRÅDER¦x\y¦_x¦_x.y¦a?b¦N_1¦Today1x¦Field_1¦taxrate¦@TaxRate¦@Områder¦-TaxRate¦TaxRate%¦TaxRate:N9¦N9:TaxRate¦SUM(TaxRate:N9)¦SUM(N2:TaxRate)¦TaxRate#¦SUM(Områder Data!2:3)¦(A1:B2,C3)¦SUM((A1,B2))¦SUM((A1:B2,N:N))¦A1:C3 B1:B9¦SUM(N:N 2:2)¦SUM(N:N  2:5)¦AREAS((A1,B1:B2))¦AREAS((N:N,T:T))¦RANK(A1,(A1:A3,C1:C3))¦INDEX((A1:A3,C1:C3),1,1,2)¦LARGE((N:N,T:T),1)¦SMALL((N1:N3,T1:T3),2)¦A1:INDEX(N:N,9)¦INDEX(N:N,1):INDEX(N:N,9)¦INDEX(N:N,2):N9¦OFFSET(N1,1,0):N9¦XLOOKUP(1,A:A,N:N):XLOOKUP(2,A:A,N:N)¦IF(A1,N1,T1):N9¦CHOOSE(1,N1,T1):T9¦INDIRECT("A1"):B2¦SWITCH(1,1,N1):N3¦IFS(TRUE,N1):N3¦TAKE(N1:N9,1):N9¦DROP(N1:N9,1)¦SUM(LAMBDA(x,x)(N1):N5)¦SUM((N1):N5)¦SUM((N1):(N5))¦SUM(N1:(N5))¦SUM($N$1:N1)¦SUM(N$1:N1)¦SUM(N1:T1)¦SUM(N1:N)¦SUM(N:N9)¦N1#¦SUM(N1#)¦Data!N1#¦@N1#¦N1#:N9¦INDEX(N1#,1)¦SUM(N1:N1#)¦N1#+1¦N1#%¦SUM(N1#,T1#)¦(N1)#¦(N1#)¦INDEX(N:N,1)#¦@N1:N9¦@Orders[Qty]¦@INDEX(N:N,1)¦@SUM(N1)¦-@N:N¦@N:N*2¦1+@N:N¦@(N1:N9)¦@MyFn(1)¦@LAMBDA(x,x)(1)¦@{1,2}¦@Data!N:N¦@N1¦SUM(@N:N,1)¦@@N1:N9¦@-N1¦@"a"¦@1¦@TRUE¦IF(@N:N>1,1,2)¦@Data!N2:N5+1¦@OFFSET(N1,1,1)¦@IF(TRUE,N1:N3)¦@INDIRECT("N1:N3")¦LET(q1,QUARTILE(N:N,1),q3,QUARTILE(N:N,3),q3-q1)¦LET(r,A1:C3,SUM(r))¦LET(r,ROWS(N:N),c,COLUMNS(N:T),r*c)¦MAKEARRAY(2,2,LAMBDA(r,c,INDEX(A1:C3,r,c)))¦MAKEARRAY(3,3,LAMBDA(r,c,IF(r=c,1,0)))¦BYROW(A1:C3,LAMBDA(r,MAX(r)))¦BYCOL(A1:C3,LAMBDA(c,MAX(c)))¦BYROW(A1:C3,LAMBDA(r,TEXTJOIN(",",TRUE,r)))¦REDUCE(0,A1:A3,LAMBDA(a,c,a+c))¦SCAN(0,A1:A3,LAMBDA(a,c,a+c))¦MAP(A1:A3,LAMBDA(c,c*2))¦LET(c,A1:A3,r,B1:B3,SUM(c*r))¦LAMBDA(r,r*2)(3)¦LET(f,LAMBDA(r,r+1),f(1))¦LET(c,LAMBDA(x,x),c(1))¦LET(r,1,c,2,r+c)¦LET(R,1,r)¦LAMBDA([r],1)()¦LET(r,A1:B2,r:C3)¦LET(c,A1:B2,SUM(c))+SUM(C:C)¦LET(r,A1,r#)¦LET(r,1,-r%)¦“a”¦SUM(A1；B1)¦SUM(A1;B1)¦1−1¦1–1¦ＳＵＭ(A1)¦SUM（A1）¦SUM(Ａ１)¦A1≥1¦A1*−1¦1,5¦SUM(1,5)¦1 000¦1.5e¦1.5.2¦.¦..¦A1..B2¦SUM(A1..B2)¦A1:B2:C3¦SUM(A1:A)¦1:A¦A:1¦SUM(1:1 A:A)¦A1:1¦SUM(-1:1)¦SUM(1:1:2:2)¦SUM(A1,(B1,C1),D1)¦SUM(,A1)¦SUM(A1,)¦IF(A1)¦IF(A1,1,2,3)¦IF()¦NOW(1)¦A1 B1¦A1 1¦"a" "b"¦"a""¦'a'¦[a]¦(¦)¦()¦SUM()¦SUM(())¦{}¦{A1}¦{1,{2}}¦{1,2;3}¦{"a",TRUE,#N/A,-1.5}¦{ 1 , 2 ; 3 , 4 }¦#REF!A1¦#REF!+1¦SUM(#REF!,1)¦SUM(#REF!:A1)¦SUM(Data!#REF!)¦Nope!A1¦'Data!A1¦Data'!A1¦Data!!A1¦Data!¦!A1¦Data!A1:My sheet!B2¦'Data'!'A1'¦Data!(A1)¦Data!"a"¦Data!1¦Data!SUM(A1)¦_xlfn.STDEV.S(A1:A3)¦_xlfn._xlws.SORT(A1:A3)¦_xlws.SORT(A1:A3)¦_xlfn.LET(_xlpm.x,1,_xlpm.x)¦LET(_xlpm.x,1,_xlpm.x)¦_xlpm.x¦_xleta.SUM¦BYROW(A1:C3,_xleta.SUM)¦_xlfn.SUM(A1)¦_xlfn.NOPE(A1)¦_xlfn.ANCHORARRAY(A1)¦ANCHORARRAY(A1)¦SINGLE(A1)¦_xludf.FOO(1)¦_xll.FOO(1)¦XLFN.FOO(1)¦TRUE(1)¦TRUE+1¦TRUE:TRUE¦TRUE1¦TRUE.x¦FALSE!A1¦true()¦LOG10¦LOG10(1)¦LOG10:LOG11¦SUM(LOG10:LOG11)¦LOG10 (1)¦ATAN2(1,1)¦ATAN2¦DAYS360(1,2)¦HEX2DEC("A")¦BIN2DEC¦IMLOG10(1)¦IMLOG2(1)¦CEILING.PRECISE(1.5)¦ECMA.CEILING(1.5,1)¦NETWORKDAYS.INTL(1,9)¦WORKDAY.INTL(1,9)¦ERF.PRECISE(1)¦F.DIST(1,1,1,TRUE)¦F.TEST(N1:N9,T1:T9)¦Z.TEST(N1:N9,1)¦T.INV.2T(0.5,3)¦CHISQ.DIST.RT(1,1)¦FORECAST.ETS(9,N2:N9,A2:A9)¦PERCENTRANK.INC(N1:N9,1)¦AVERAGEIFS(N:N,T:T,">1",A:A,"<5")¦MAXIFS(N:N,T:T,1)¦COUNTBLANK(N:N)¦CONCATENATE(A1,"b")¦DATEVALUE("2024-01-01")¦DCOUNT(A1:C9,1,A1:A2)¦DGET(Orders[#All],"N",A1:A2)¦DSUM(Orders[#All],Orders[[#Headers],[N]],A1:A2)¦FREQUENCY(N1:N9,T1:T9)¦LINEST(N2:N9,T2:T9,TRUE,TRUE)¦MMULT(A1:B2,A1:B2)¦INDEX(LINEST(N2:N9,T2:T9),1,2)¦NPV(0.1,N2:N9)¦XIRR(N2:N9,T2:T9)¦PMT(0.05/12,360,-100000)¦CUMIPMT(0.01,12,100,1,12,0)¦TEXT(A1,"[$-406]d. mmmm yyyy")¦TEXT(A1,"0.0%")¦MID(A1,FIND("(",A1)+1,FIND(")",A1)-FIND("(",A1)-1)¦SUBSTITUTE(A1,"""","")¦TRIM(MID(SUBSTITUTE(A1,",",REPT(" ",99)),99*2-98,99))¦CHOOSE(MOD(A1,3)+1,"a","b","c")¦SUMPRODUCT((MONTH(N2:N9)=1)*(T2:T9))¦SUMPRODUCT(1/COUNTIF(N2:N9,N2:N9))¦INDEX(N:N,MATCH(1,INDEX((A:A=A1)*(T:T=1),0),0))¦INDEX(N:N,AGGREGATE(15,6,ROW(N2:N9)/(N2:N9>1),1))¦COUNTIF(N:N,"*"&A1&"*")¦COUNTIFS(N:N,">="&DATE(2024,1,1),N:N,"<"&DATE(2025,1,1))¦OFFSET(N1,0,0,COUNTA(N:N),1)¦SUM(INDIRECT("N"&1&":N"&9))¦SUM(INDIRECT("'"&A1&"'!N:N"))¦N1^0.5¦N1^-0.5¦-N1^2¦(-N1)^2¦5%*N1¦N1*5%%¦N1*-1¦N1/-T1¦N1--T1¦N1+-T1¦"a"&"b"="ab"¦NOT(A1=B1)¦A1<>""¦A1=""""¦TODAY()-N1¦NOW()-1/24¦TIME(1,,)¦DATE(2024,1,)¦IF(A1="",,1)¦ISERROR(N1/0)¦IFNA(VLOOKUP(A1,N:T,2,FALSE),"-")¦SORTBY(Orders,Orders[N],-1)¦TAKE(SORT(Orders[N],,-1),3)¦SUM(TAKE(Orders[N],-3))¦TOROW(Orders[[Qty]:[DAY]])¦BYROW(Orders[[Qty]:[DAY]],LAMBDA(row,SUM(row)))¦BYROW(Orders[[Qty]:[DAY]],LAMBDA(r,SUM(r)))¦LET(t,Orders[N],r,ROWS(t),r)¦LET(d,FILTER(Orders,Orders[N]>1),CHOOSECOLS(d,2))¦LET(src,Orders[N],u,UNIQUE(src),HSTACK(u,COUNTIF(src,u)))`,
);
/** Variables, and functions that are handed over. */
const CALLS = split(
  String.raw`MAKEARRAY(3,3,LAMBDA(r,c,r*c))¦MAKEARRAY(3,3,LAMBDA(row,col,row*col))¦MAKEARRAY(2,2,LAMBDA(rr,cc,rr+cc))¦LET(c,1,c)¦LET(r,1,r)¦LET(rc,1,rc)¦LAMBDA(r,r)(1)¦LAMBDA(c,c)(1)¦BYROW(A1:C3,LAMBDA(r,SUM(r)))¦BYCOL(A1:C3,LAMBDA(c,SUM(c)))¦BYROW(A1:C3,LAMBDA(row,SUM(row)))¦BYCOL(A1:C3,LAMBDA(col,MAX(col)))¦LET(n,N(A1),n)¦LET(t,T(A1),t&"x")¦LET(date,DATE(2024,1,1),date+1)¦LET(in,1,in)¦LET(år,1,år)¦LET(日,1,日)¦LET(x²,1,x²)¦LET(ß,1,ß)¦LET(é,1,É)¦LET(a.b,1,a.b)¦LET(a_1,1,a_1)¦LET(_,1,_)¦LET(\,1,\)¦LET(\a,1,\a)¦LET(a?,1,a?)¦LET(a\b,1,a\b)¦LET(x1,1,x1)¦LET(x1y,1,x1y)¦LET(abcd1,1,abcd1)¦LET(xfe1,1,xfe1)¦LET(a0,1,a0)¦LET(a1048577,1,a1048577)¦LET(r1,1,r1)¦LET(r_1,1,r_1)¦LET(r1c,1,r1c)¦LET(c1,1,c1)¦LET(r0c0,1,r0c0)¦LET(e1,1,e1)¦LET(true,1,true)¦LET(x,1,LET(x,x+1,x))¦LET(x,1,y,LAMBDA(x,x+1)(x),x+y)¦LET(f,LAMBDA(x,x+1),f(f(1)))¦LET(fact,LAMBDA(self,k,IF(k<2,1,k*self(self,k-1))),fact(fact,5))¦LET(f,LAMBDA(x,LAMBDA(y,x+y)),f(1)(2))¦LET(f,LAMBDA(x,LAMBDA(y,x+y)),g,f(1),g(2))¦LET(x,,1)¦LET(x,1,)¦LAMBDA(1)()¦LAMBDA(x,x)¦LAMBDA(x,[y],[z],x)(1)¦LAMBDA(x,[y],IF(ISOMITTED(y),x,y))(1)¦LET(sum,1,SUM(sum))¦LET(N,N:N,SUM(N))¦LET(N,N:N,SUM(N:N))¦LET(n,N2:N5,SUM(n)+SUM(N:N))¦LET(tbl,Orders,INDEX(tbl,1,1))¦LET(h,Orders[#Headers],h)¦LET(orders,1,orders)¦LET(orders,1,orders+SUM(Orders[Qty]))¦LET(taxrate,1,taxrate+TaxRate)¦LET(TaxRate,TaxRate*2,TaxRate)¦LET(data,Data!A1,data)¦LET(data,Data!A1,data+Data!A2)¦LET(jan,Jan!A1,jan)¦LET(MyFn,1,MyFn)¦LET(myfn,LAMBDA(x,x),myfn(1))¦LET(scale,2,scale*A1)¦LET(scale,LAMBDA(x,x),scale(1))¦LET(split,1,split)¦LET(x,1,x)+LET(y,2,y)¦LET(x,1,x)%¦SUM(LET(x,N:N,x))¦LET(x,N1:N9,SUM(x N2:N3))¦LET(x,N1:N9,SUM(N2:N3 x))¦LET(a,N1,b,N9,SUM(a:b))¦LET(a,N1,SUM(a:N9))¦LET(a,N1,SUM(N9:a))¦LET(a,N1,a#)¦LET(a,N1:N9,@a)¦LET(a,N1:N9,-a)¦LET( a , N1 , a )¦LET(¶ a, N1,¶ b, a*2,¶ a+b¶)¦LET(a,{1,2},a*2)¦LET(a,"x",a&a)¦LET(a,SUM,a(N:N))¦LET(a,SUM,b,a,b(N:N))¦LET(max,MAX(N:N),min,MIN(N:N),max-min)¦LET(if,1,if)¦LET(if,IF(1,2,3),if)¦LET(and,AND(TRUE),and)¦LET(or,1,or+1)¦LET(not,1,not)¦LET(pi,PI(),pi*2)¦LET(day,DAY(A1),month,MONTH(A1),year,YEAR(A1),DATE(year,month,day))¦LET(int,INT(A1),int)¦LET(len,LEN(A1),LEFT(A1,len))¦LET(row,ROW(),row)¦LET(col,COLUMN(),col)¦LET(rows,ROWS(N:N),rows)¦LET(value,VALUE(A1),value)¦LET(index,1,INDEX(N:N,index))¦LET(filter,FILTER(N1:N9,N1:N9>1),ROWS(filter))¦LET(log10,1,log10)¦LET(LOG10,LOG10(5),LOG10)¦LET(atan2,1,atan2)¦LET(bin2dec,1,bin2dec)¦LET(let,1,let)¦LET(lambda,1,lambda)¦LAMBDA(let,let)(1)¦LAMBDA(x,LET(y,x,y))(1)¦LAMBDA(a,b,a:b)(N1,N5)¦SUM(LAMBDA(a,b,a:b)(N1,N5))¦LAMBDA(a,a)(LAMBDA(b,b)(1))¦(LAMBDA(a,a))(1)¦LAMBDA(a,b,a+b)(,1)¦LAMBDA()¦LAMBDA(a,)(1)¦LET(a,1,b,2)¦LET(1,2,3)¦LET(a,1)¦REDUCE(0,N1:N9,LAMBDA(a,v,a+v))¦REDUCE(,N1:N9,LAMBDA(a,v,a+v))¦SCAN("",N1:N3,LAMBDA(a,v,a&v))¦REDUCE("",SEQUENCE(3),LAMBDA(t,n,t&n))¦MAP(N1:N3,T1:T3,LAMBDA(n,t,n*t))¦MAP(SEQUENCE(3),LAMBDA(n,SUM(N:N)*n))¦BYROW(A1:C3,SUM)¦REDUCE(0,N1:N3,SUM)¦MAP(N1:N3,T)¦MAP(N1:N3,N)¦MAP(N1:N3,n)¦MAP(N1:N3,ABS)¦GROUPBY(N1:N9,T1:T9,SUM)¦GROUPBY(A1:A9,B1:B9,HSTACK(SUM,COUNT,LAMBDA(x,MAX(x))))¦GROUPBY(A1:A9,B1:B9,VSTACK(HSTACK("a","b"),HSTACK(SUM,COUNT)))¦PIVOTBY(A1:A9,B1:B9,N1:N9,PERCENTOF)¦GROUPBY(A1:A9,N1:N9,SUM,,0,-2,A1:A9>1)¦BYCOL(A1:C3,STDEV.S)¦BYROW(A1:C3,CONCAT)¦LET(f,IF(A1,SUM,MAX),f(N:N))¦LET(f,SUM,BYROW(A1:C3,f))¦SWITCH(A1,1,SUM,2,MAX)(N:N)¦IFS(TRUE,SUM)(N:N)¦XLOOKUP("a",{"a","b"},HSTACK(SUM,MAX))(N:N)¦(SUM)(1)¦SUM(1)(2)¦IF(1,SUM)(N:N)¦INDEX(HSTACK(SUM,MAX),2)(N:N)¦BYROW(A1:C3,LAMBDA(q,SUM(q)+SUM(N:N)))¦SORT(N:N,,-1)¦UNIQUE(N:N)¦TOCOL(N:N,1)¦VSTACK(N1:N3,T1:T3)¦HSTACK(N:N,T:T)¦CHOOSECOLS(N:T,1,3)¦WRAPROWS(N1:N9,3)¦EXPAND(N1:N3,5,,"")¦TEXTSPLIT(A1,,CHAR(10))¦TEXTBEFORE(A1,"x",-1)`,
);
/** What Excel leaves empty when it opens a file that doesn't mark them as formulas that can fill several cells. */
const EMPTY = split(
  String.raw`LAMBDA(x,IFNA(TEXTBEFORE(x,"-"),x))("ab")¦SUM(MAP(A2:A3,LAMBDA(c,CELL("row",c))))¦FormatOf(A2)¦LET(f,LAMBDA(c,CELL("row",c)),f(A2))¦MAP(A2,LAMBDA(c,ROW(c)))¦MAP(A2,FormatOf)¦IF(A2>0,FormatOf(A2),"")`,
);
/** Tables, and functions and columns with the same letters. */
const TABLES = split(
  String.raw`Orders¦Orders[]¦INDEX(Orders,1,2)¦orders[qty]¦ORDERS[[#headers],[qty]]¦Orders[N]¦Orders[DAY]¦Orders[Sum]¦SUM(Orders[Sum])¦Orders[[N]:[DAY]]¦Orders[Unit price]¦Orders[[Unit price]]¦Orders[Total %]¦Orders[[Total %]]¦Orders[It''s]¦Orders[A'#]¦Orders[['[x']]]¦Orders['[x']]¦Orders[ lead]¦Orders[[ lead]]¦Orders[a¶b]¦Orders[[a¶b]]¦Orders[Unit, price]¦Orders[[Unit, price]]¦Orders[x:y]¦Orders[[x:y]]¦Orders[1]¦Orders[2024]¦Orders[A1]¦Orders[R]¦Orders[TRUE]¦Orders[Amount (DKK)]¦Orders[[Amount (DKK)]]¦Orders[Pris/stk.]¦Orders[År]¦Orders[år]¦Orders['@home]¦Orders[tail ]¦Orders[[tail ]]¦Orders[a  b]¦Orders[a b]¦Orders[Straße]¦Orders[STRASSE]¦Orders[O"k]¦Orders[[O"k]]¦Orders[x&y]¦Orders[{b}]¦Orders[[{b}]]¦Orders[é]¦Orders[É]¦Orders[éx]¦Orders[[#Data],[Qty]]¦Orders[[#Data],[#Totals],[Qty]]¦Orders[#Totals]¦Orders[#Data]¦Orders[[#All]]¦Orders[[#All],[Qty]:[DAY]]¦Orders[[#Headers],[#Data],[Qty]]¦Orders[[#Headers],[Qty]:[DAY]]¦Orders[[#Headers],[Total %]]¦Orders[ [#Headers] , [Qty] ]¦Orders[[#Headers], [Qty]]¦Orders[ [Qty]:[DAY] ]¦Orders[[Qty] : [DAY]]¦Orders[[Qty],[DAY]]¦SUM(Orders[[Qty]:[DAY]] Orders[N])¦Orders[Qty]:Orders[DAY]¦SUM(Orders[Qty]:Orders[DAY])¦SUM(Orders[Qty],N:N)¦SUM(Orders[Qty] Data!3:3)¦COUNTIFS(Orders[Qty],">"&Orders[[#Headers],[Qty]])¦SUMIFS(Orders[Qty],Orders[N],N1,Orders[DAY],"<"&DAY(A1))¦SUMPRODUCT((Orders[N]=N1)*(Orders[DAY]>1)*Orders[Qty])¦FILTER(Orders,Orders[N]>1)¦FILTER(Orders[[Qty]:[DAY]],Orders[N]>1,"")¦XLOOKUP(N1,Orders[N],Orders[Unit price],"",0)¦INDEX(Orders[Qty],MATCH(1,Orders[N],0))¦INDEX(Orders[Qty],1):INDEX(Orders[Qty],3)¦Orders[[#This Row],[Qty]]¦Orders[@]¦Orders[@[Unit price]]¦Orders[Nope]¦Table1[Col1]¦SUM(Table1[[Col1]:[Col2]])¦Table1[[#All],[Col1]]¦Data!Orders¦Data!Orders[Qty]¦@Orders[N]¦-Orders[N]¦Orders[N]%¦Orders[N]#¦LET(n,Orders[N],SUM(n))¦SUM(Orders[N]:N9)¦Orders[Qty]=Orders[N]¦CONVERT(A1,"m","ft")¦DATEDIF(A1,B1,"m")¦GETPIVOTDATA("x",N1)¦CELL("filename",N1)¦FORMULATEXT(N1)¦HYPERLINK("#N!N1","x")¦NORM.S.DIST(1,TRUE)¦T.TEST(N1:N9,T1:T9,2,1)¦MyUdf(N:N)¦my.udf(1)¦USDOLLAR(1)¦DOLLAR(1)¦PHONETIC(A1)¦EUROCONVERT(1,"DEM","EUR")¦SHEET("N")¦SHEETS(Jan:Feb!A1)¦ISREF(N:N)¦COLUMN(N:N)¦COLUMNS(N:T)¦ROW(5:9)¦ADDRESS(1,14)¦AGGREGATE(9,6,N:N)¦SUBTOTAL(9,N:N)¦CEILING(1.5,1)¦CEILING.MATH(1.5)¦FLOOR.MATH(1.5)¦ISO.CEILING(1.5)¦RANDARRAY(2,2,1,9,TRUE)¦REGEXTEST(A1,"[0-9]+")¦REGEXREPLACE(A1,"\d","x")¦TRIMRANGE(N:N)¦N:.N¦N.:N¦N.:.N¦N2:.N9¦SUM(N.:.T)¦Data!N:.N¦SUM(Data!N.:.N)¦SUM(1:.1)¦LET(n,N:.N,SUM(n))¦XLOOKUP(N1,N.:.N,T.:.T)¦@N:.N¦A:A¦n:n¦day:day¦SUM(if:if)¦N:T¦T:N¦$N:T¦SUM($N:$N)¦1:1¦$1:1¦1:1048576¦A:XFD¦N:N*2¦N:N&T:T¦N:N=T:T¦IF(N:N>T:T,N:N,T:T)¦MAX(IF(A:A=A1,N:N))¦LOOKUP(2,1/(N:N<>""),N:N)¦SUM(N:N)/SUM(T:T)¦OR(N:N="x")¦NOT(N1)¦NOT(N:N)¦A1048577¦XFE1¦XFE:XFE¦R1C1¦RC¦R¦C¦SUM(R:R)¦SUM(C:C)¦SUM(R:C)¦SUM(R1:R9)¦SUM(C1:C9)¦R1+C1¦true¦IF(TRUE,FALSE)¦NA¦PI¦PI()¦SUM¦T.TEST¦N¦T¦nobody¦nobody+1¦nobody(1)¦SUM(nobody)¦a.b.c¦IF(A1,,)¦IF(A1,)¦SUM(,)¦SUM(,,1)¦CHOOSE(2,,1)¦INDEX(N:N,,1)¦INDEX(N1:T9,,1)¦INDEX(N1:T9,1,)¦OFFSET(N1,,1)¦OFFSET(N1,,,3)¦VLOOKUP(N1,N:T,2,)¦VLOOKUP(N1,A:N,3,0)¦HLOOKUP(N1,1:5,3,0)¦XMATCH(N1,N:N)¦MATCH(1,(N1:N9=1)*(T1:T9=2),0)`,
);
/** Rows of sheets that are called by years, and numbers with too many points. */
const YEARS = split(
  String.raw`SUM(2022:2025!A1)¦SUM(2022:2023!A1:A9)¦AVERAGE(2022:2025!A2)¦SUM(2024:Data!A1)¦SUM(2022:2023!A:A)¦SUM(2022:2023!1:2)¦SUM(2022:2023!$A$1)¦SUM(A1,2022:2023!A1)¦COUNT(2022:2023!A1:B2)¦SUM(2022:2023!A1#)¦SUM(@2022:2023!A1)¦SUM(-2022:2023!A1)¦SUM(A1:2022:2023!A1)¦SUM(1:2022:2023!A1)¦SUM(2022:2023:2025!A1)¦SUM(2025:2022!A1)¦SUM(2022:2022!A1)¦SUM(007:2022!A1)¦SUM(1e3:2022!A1)¦SUM(2024Q1:2022!A1)¦SUM(2022:007!A1)¦SUM(2022:1E3!A1)¦SUM(7:2022!A1)¦SUM(2022:2030!A1)¦SUM(2022:2023!TaxRate)¦SUM(Feb:Jan!A1)¦SUM(Jan:Jan!A1)¦SUM('2022:2023'!A1)¦SUM('2023:2022'!A1)¦SUM('Feb:Jan'!A1)¦SUM(2022:2023!A1)*2022¦IF(2022>2023,1,SUM(2022:2023!A1))¦2022:2023!A1¦SUM(2022 :2023!A1)¦SUM(2022: 2023!A1)¦SUM(2022:'2023'!A1)¦SUM($2022:2023!A1)¦SUM(+2022:2023!A1)¦@2..3¦5..Price¦2..3¦1E3.Price`,
);
/** What stands close to something that Excel can read. */
const CLOSE = split(
  String.raw`SUM(Data!Data!A1)¦Data!Data!Orders[Qty]¦SUM(Data!Data!Orders)¦Data!Data!TaxRate¦SUM(1.:3!A1)¦SUM(A1:.B2!A1)¦SUM(Orders[Qty]!A1)¦SUM(Feb:2024!A1)¦SUM('Feb:2024'!A1)¦A1. A1¦A1. A1.¦SUM(A1. 1:1)¦A1.x(1)¦A1.B2(1)¦$A$1.x(1)¦A1:B2.x(1)¦A1.E1.5(1)(1)¦LET(v,A1,v.x(1))¦Q1.Sales(1)¦TaxRate.x(1)¦Data!#N/A¦Data!#REF!¦[1]Data!#REF!¦'Data:S3'!#REF!¦Jan:Feb!#REF!¦SUM(Data!3..Data:S3!A1)¦[Prices.xlsx]!3..Data:S3!n¦[Prices.xlsx]!Rate×[Prices.xlsx]!Rate¦SUM(1:2:Data!A1)¦SUM($1:2:Data!A1)¦SUM(1:2024Q1!A1)¦SUM($1:2024Q1!A1)¦SUM(1:2:2024Q1!A1)¦SUM(A1:2:Data!A1)¦SUM(A1:B2:2024Q1!A1)¦COUNTA(Orders[[#Headers],[#Data],[#Totals]])¦COUNTA(Orders[[Qty],#Data])¦COUNTA(Orders[[Qty]:#Data])¦COUNTA(Orders[[#Data],Qty])¦COUNTA(Orders['[x']:[Qty]])¦COUNTA(Orders[@'[x']:[Qty]])¦COUNTA(Orders[[Qty]:a_b])¦COUNTA(Orders[@x:y])¦COUNTA(Orders[[x:y]:[Qty]])¦SUM(A1:.B9[Qty])¦A1:@(1)¦A1:@SUM(1)¦LAMBDA([1x],1)(2)¦LAMBDA([?x],1)(2)¦LAMBDA([x?],1)(2)¦LET(?x,1,?x)¦taxrate*2¦A1:.B9.[Qty]¦x.[1]Data!A1¦A1.[1]Data!B1¦A1:.B9.[1]Data!A1¦A1:.[1]Data!A1¦COUNTA(Orders[[Qty]:[a_b],[#Data]])¦COUNTA(Orders[[Qty]:[a_b],[#Data]:[N]])¦COUNTA(Orders[[Qty]:[a_b]:[N]])¦COUNTA(Orders[[#Headers],Qty])¦COUNTA(Orders[Qty,[#Headers]])¦COUNTA(Orders[[#Headers],Qty:a_b])¦COUNTA(Orders[Qty:a_b,[#Headers]])¦COUNTA(Orders[[#Headers], Qty : a_b])¦COUNTA(Orders[[#Headers],Qty:[a_b]])¦COUNTA(Orders[Qty:[a_b],[#Headers]])¦COUNTA(Orders[[#Headers], Qty : [a_b]])¦COUNTA(Orders[[#Headers],[Qty]])¦COUNTA(Orders[[Qty],[#Headers]])¦COUNTA(Orders[[#Headers],[Qty]:a_b])¦COUNTA(Orders[[Qty]:a_b,[#Headers]])¦COUNTA(Orders[[#Headers], [Qty] : a_b])¦COUNTA(Orders[[#Headers],[Qty]:[a_b]])¦COUNTA(Orders[[Qty]:[a_b],[#Headers]])¦COUNTA(Orders[[#Headers], [Qty] : [a_b]])¦COUNTA(Orders[Qty,[#Data]])¦COUNTA(Orders[[#Data],Qty:a_b])¦COUNTA(Orders[Qty:a_b,[#Data]])¦COUNTA(Orders[[#Data], Qty : a_b])¦COUNTA(Orders[[#Data],Qty:[a_b]])¦COUNTA(Orders[Qty:[a_b],[#Data]])¦COUNTA(Orders[[#Data], Qty : [a_b]])¦COUNTA(Orders[[#Data],[Qty]])¦COUNTA(Orders[[Qty],[#Data]])¦COUNTA(Orders[[#Data],[Qty]:a_b])¦COUNTA(Orders[[Qty]:a_b,[#Data]])¦COUNTA(Orders[[#Data], [Qty] : a_b])¦COUNTA(Orders[[#Data],[Qty]:[a_b]])¦COUNTA(Orders[[#Data], [Qty] : [a_b]])¦COUNTA(Orders[[#Headers],[#Data],Qty])¦COUNTA(Orders[Qty,[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data],Qty:a_b])¦COUNTA(Orders[Qty:a_b,[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data], Qty : a_b])¦COUNTA(Orders[[#Headers],[#Data],Qty:[a_b]])¦COUNTA(Orders[Qty:[a_b],[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data], Qty : [a_b]])¦COUNTA(Orders[[#Headers],[#Data],[Qty]])¦COUNTA(Orders[[Qty],[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data],[Qty]:a_b])¦COUNTA(Orders[[Qty]:a_b,[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data], [Qty] : a_b])¦COUNTA(Orders[[#Headers],[#Data],[Qty]:[a_b]])¦COUNTA(Orders[[Qty]:[a_b],[#Headers],[#Data]])¦COUNTA(Orders[[#Headers],[#Data], [Qty] : [a_b]])¦COUNTA(Orders[[#Data],[#Totals],Qty])¦COUNTA(Orders[Qty,[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals],Qty:a_b])¦COUNTA(Orders[Qty:a_b,[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals], Qty : a_b])¦COUNTA(Orders[[#Data],[#Totals],Qty:[a_b]])¦COUNTA(Orders[Qty:[a_b],[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals], Qty : [a_b]])¦COUNTA(Orders[[#Data],[#Totals],[Qty]])¦COUNTA(Orders[[Qty],[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals],[Qty]:a_b])¦COUNTA(Orders[[Qty]:a_b,[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals], [Qty] : a_b])¦COUNTA(Orders[[#Data],[#Totals],[Qty]:[a_b]])¦COUNTA(Orders[[Qty]:[a_b],[#Data],[#Totals]])¦COUNTA(Orders[[#Data],[#Totals], [Qty] : [a_b]])¦COUNTA(Orders[#Headers,Qty])¦COUNTA(Orders[Qty,#Headers])¦COUNTA(Orders[#Headers,Qty:[a_b]])¦COUNTA(Orders[#Headers,[Qty]])¦COUNTA(Orders[[Qty],#Headers])¦COUNTA(Orders[#Headers,[Qty]:[a_b]])¦COUNTA(Orders[#Data,Qty])¦COUNTA(Orders[Qty,#Data])¦COUNTA(Orders[#Data,Qty:[a_b]])¦COUNTA(Orders[#Data,[Qty]])¦COUNTA(Orders[#Data,[Qty]:[a_b]])¦COUNTA(Orders[[#Data],#Headers])¦COUNTA(Orders[#Data,[#Headers]])¦COUNTA(Orders[[#Headers],#Data,Qty])¦COUNTA(Orders[[#Headers],[#Data],#Totals])¦COUNTA(Orders[[Qty],a_b])¦COUNTA(Orders[Qty,[a_b]])¦COUNTA(Orders[[#Data],Unit price])¦COUNTA(Orders[[#Data], Unit price ])¦COUNTA(Orders[[#Data], lead])¦COUNTA(Orders[[#Data],Unit, price])¦COUNTA(Orders[[#Data],x:y])¦COUNTA(Orders[[#Data],x:y:Qty])¦COUNTA(Orders[[#Data],Nope])¦COUNTA(Orders[[#Data],@Qty])¦COUNTA(Orders[@[#Data],Qty])¦COUNTA(Orders[@[#Totals],[Qty]])¦COUNTA(Orders[@Qty,[#Data]])¦COUNTA(Orders[@Qty:a_b,[#Data]])¦COUNTA(Orders[@[Qty]:a_b])¦COUNTA(Orders[@Qty:[a_b]])¦COUNTA(Orders[@Qty:a_b])¦COUNTA(Orders[[#This Row],Qty])¦COUNTA(Orders[[#This Row],Qty:a_b])¦COUNTA(Orders[[Qty]:a_b:N])¦COUNTA(Orders[[Qty]:[a_b]:N])¦COUNTA(Orders[Qty:a_b])¦COUNTA(Orders[[#Data],'[x']])¦COUNTA(Orders[[#Data],It''s])¦COUNTA(Orders[@[#This Row],Qty])¦COUNTA(Orders[@[#This Row],[Qty]])¦COUNTA(Orders[[#Data],@home])¦COUNTA(Orders[[#Data],'@home])¦COUNTA(Orders[[#Data] , Qty])¦COUNTA(Orders[[#Data],Qty : [a_b]])¦COUNTA(Orders[[#Data],Qty:[a_b],[#Totals]])¦COUNTA(Orders[[#Data],Qty,[#Totals]])¦COUNTA(Orders[[#Data],[Qty],[#Totals]])¦COUNTA(Orders[[#Data],])¦COUNTA(Orders[[#Data],N])¦COUNTA(Orders[[#Data],2024])¦COUNTA(Orders[[#Data],A#])¦COUNTA(Orders[[#Data],A'#])¦COUNTA(Orders[[#Data],O"k])¦COUNTA(Orders[[#Data],{b}])¦COUNTA(Orders[[#Data],x&y])¦COUNTA(Orders[[#Data],Amount (DKK)])¦COUNTA(Orders[[#Data],Total %])¦COUNTA(Orders[[#All],Qty])¦[[#Headers],Qty]¦[[#This Row],Qty]¦COUNTA(Mine[[#Data],calc])¦COUNTA(Orders[[#Data],Straße:[Qty]])¦XFE:AB¦@XFE:AB¦TaxRate:AB¦R0×31¦R0×31#¦C0÷2¦B.:B...5¦x? N(1)¦TaxRate DAY(1)¦[Qty]\é¦SUM(@A1 : B2)¦SUM(@A1 :B2)¦SUM(@A1: B2)¦SUM(@A1 : B2 : C3)¦SUM(@A1 : B2#)¦SUM(@A1 #)¦SUM(@Orders : A1)¦SUM(@Orders[Qty] : A1)¦SUM(@INDEX(A1:B9,1) : B2)¦SUM(@(A1) : B2)¦SUM((@A1) : B2)¦SUM(@A1 : @B2)¦SUM(@A1 : B2.Price)¦SUM(@@A1 : B2)¦SUM(@A:A : B2)¦SUM(@TaxRate : B2)¦LET(x,A1,SUM(@x : B2))¦SUM(B2 : @A1 : C3)¦DAY:Data!A1¦SUM(DAY:Data!A1)¦SUM('DAY:Data'!A1)¦SUM(Signs:S3!B:B)¦SUM(Feb:S3!A1)¦SUM(Jan:Feb!A1)¦SUM(Jan:DAY!A1)¦LET(DAY,A1,SUM(DAY:Data!A1))¦SUM(DAY:DAY!A1)¦A:XFD.[a b]¦D:E.[Price]¦Data!D:E.[Price]¦D : E.[Price]¦A1:E.[Price]¦N:E.[Price]¦E.[Price]:D¦LET(E,A1,D:E.[Price])¦A1:Q1.Sales¦SUM(C1 : Q1.Sales)¦Q1.Sales:A1¦LET (A1,A2)¦LET (w,1,w)¦LAMBDA (A1,A2)¦SUM (A1,A2)¦(A1)(1)¦(A1:B2)(1)¦((A1,B2))(1)¦(A1,B2)(1)¦(A1+1)(1)¦(-A1)(1)¦(A1%)(1)¦("a")(1)¦({1,2})(1)¦(TRUE)(1)¦(#REF!)(1)¦(#N/A)(1)¦(A1#)(1)¦(@A1)(1)¦(TaxRate)(1)¦(MyFn)(1)¦(MyFn(1))(1)¦(Orders[Qty])(1)¦(INDEX(A:A,1))(1)¦(SUM(1))(1)¦(IF(1,A1))(1)¦(IF(1,MyFn))(2)¦(IF(1,SUM))(A1)¦(CHOOSE(1,SUM,MAX))(A1)¦(SUM)(A1)¦(ABS)(A1)¦(A1.Price)(1)¦(LAMBDA(a,a))(1)(2)¦(LAMBDA(a,a) )(1)¦(LAMBDA(a,a)) (1)¦LAMBDA(a,a) (1)¦( LAMBDA(a,a))(1)¦LET(f,LAMBDA(x,x),(f)(1))¦LET(f,SUM,(f)(A1:A2))¦(A:A)(1)¦(nobody)(1)¦(nobody(1))(1)¦(LAMBDA(a,a)+1)(1)¦((A1)(1))(2)¦(A1 A1:B2)(1)¦({1})(1)¦(LAMBDA(a,a))()¦(LAMBDA(1))()¦(LAMBDA(a,a))(,)¦SUM((LAMBDA(a,a))(1),2)¦(LAMBDA(a,a))(1)#¦@(LAMBDA(a,a))(1)¦(LAMBDA(a,A1))(1):B2¦$A$1..$B$2¦SUM(A..B)¦A1..B¦A..B2¦1..2¦SUM(1..2)¦SUM(A1...B2)¦Data!A1..B2¦SUM(Data!A1..Data!B2)¦A1..B2..C3¦SUM(A1 .. B2)¦A1.B2¦A1..xy¦TaxRate..B2¦A1..TaxRate¦A1..B2.Price¦LET(a,A1,a..B2)¦Data! A1¦Data!  A1¦Data!¶A1¦'Data'! A1¦Data!¶¶A:A¦Data! 1:1¦Data! TaxRate¦Data! #REF!¦Data !A1¦'Data' !A1¦Data! SUM(A1)¦Data! Orders[Qty]¦SUM(Data! A1:B2)¦SUM(Data!A1: B2)¦SUM(Data!A1 :B2)¦"a‹b›b"¦"a‹9›b"¦"_x000D_"¦"_x000d_x"¦Orders[lead]¦Orders[tail]¦Orders[[lead]]¦Orders[strasse]¦Orders[e‹301›x]¦Orders[E‹301›X]¦Orders[A‹30a›x]¦Signs[ lead]¦Signs[lead]¦Signs[[ lead]]¦Orders[Qt‹ad›y]¦Orders[‹feff›Qty]¦Orders[Ｑty]¦LAMBDA(a,)¦LAMBDA(a, )(1)¦LET(a,1, )¦LAMBDA(a,b,)(1,2)¦LAMBDA([a],)()¦LET(a,,1)¦LET(a,,a)¦LET(a,1,b,,a)¦2×3¦A1×2¦A1×B1¦A1 × B1¦(A1)×2¦TaxRate×2¦A1×¦A1÷2¦2÷3¦SUM(A1)×2¦A1×b¦A1:B2×2¦2×A1¦"a"×2¦×2¦{1,2}×2¦1:2×2¦A:A×2¦$A$1×2¦R0¦C0¦RC0¦R0C0¦R0C1¦R1C0¦R00¦R01C¦R1048577¦R1048577C1¦R1C16385¦R1C99999¦C0R1¦RCx¦R1048576C16384¦R0(1)¦C0(1)¦R0C0(1)¦Data!R0¦Data!R0C0¦SUM(R0:A1)¦R1x¦C1x¦RC1x¦R1C1x¦R0x¦Rx¦R1.x¦R1C1.x¦RC.x¦R.x¦C.x¦R.¦C.¦R1C¦RC1R¦R1R1¦(@A1):B2¦(@A1:A3):B2¦(@A1)#¦(@A1) A1:B2¦SUM((@A1,B2))¦(@A1).Price¦@A1(1)¦Data!r:A9¦A1 .. B2¦A1.. B2¦A1 ..B2¦LET(r1x,1,r1x)¦LET(rcx,1,rcx)¦LET(a1x,1,a1x)¦LET(r1c1x,1,r1c1x)¦LET(c1_,1,c1_)¦LET(r1_,1,r1_)¦LET(a1²,1,a1²)¦LET(a²1,1,a²1)¦LET(é,1,é)¦LET(é,1,e‹301›)¦LET(ß,1,SS)¦LET(ß,1,ss)¦LET(æ,1,ae)¦LET(x‹ad›y,1,xy)¦LAMBDA(ß,ss,1)(1,2)¦LET(x,1,X)¦LET(ÿ,1,Ÿ)¦LET(ς,1,Σ)¦LET(σ,1,ς)¦LET(ı,1,I)¦LET(ı,1,i)¦LET(k,1,‹212a›)¦TaxRate × 2¦TaxRate ×2¦TaxRate× 2¦SUM(1) × 2¦Orders[Qty]×2¦Orders[@Qty] × 2¦#N/A×2¦50%×2¦A1#×2¦LET(x,2,x × 3)¦LET(x,2,x×3)¦LET(x,2,x ×3)¦LET(x,2,3×x)¦2×-3¦2××3¦2×¦÷¦2 ÷ 3 × 4¦2×3×4¦A1×B1×C1¦A1×B1.Price¦A1:B2 × C1:D2¦'Data'!A1×2¦Data!A1×2¦Data!TaxRate×2¦TRUE×2¦"a"×"b"¦R0C¦R0C + 1¦RC0C¦(x)(1)¦LET(f,LAMBDA(a,a),(f)(1))¦LET(f,LAMBDA(a,a),(f)(1)(2))¦((A1:B2))(1)¦(A1,B1)(1)¦(Orders)(1)¦('Data'!A1)(1)¦((SUM))(A1)¦LET(a,A1,a..b)¦LET(a,A1,a.)¦A1.¦A1..¦A1.b.¦A1.b..c¦A.:B×2¦A1.:B9×2¦A:.B×2¦A1:@1¦(@1):A1¦@1,A1¦(@SUM(1))(1)¦A1:.B9:C3¦A1:.B9.Price¦SUM(A1:.B9:INDEX(B:B,5))¦"a".Price¦A1.[Price]¦nobody.[a b]¦single(A1:A3)¦Orders[[#Headers],[#Headers],[Qty]]¦SUM(A:A§)¦SUM(A:A²)¦SUM(A:Ax)¦SUM(1:2§)¦SUM(1:2²)¦SUM($A:$A§)¦SUM(A1:B2§)¦A1.§¦A1.²x¦'A1²'!A1¦A1²!A1¦'x²'!A1¦x²!A1¦A1§!A1¦'A1§'!A1¦x§!A1¦é!A1¦①!A1¦A:B×2¦$1:$2×2¦1:$2×A1¦$1:$2×Data!A1¦1:2×Data!A1¦$A:$B÷2¦B:a×¦B:a×b¦A1:B×2¦B:A1×2¦A1 .Price¦A1¶.Price¦A1 .A1¦XFE .Price¦TaxRate .Price¦(A1) .Price¦Orders .Price¦Orders[Qty] .Price¦SUM(1) .[a b]¦"a" .Price¦A1.Price .Unit¦A1. Price¦A1 . Price¦A1:B2 .Price¦2:3 .Price¦2:3.Price¦2.:.3.Price¦1 .Price¦1.5 .Price¦@A1 .Price¦A1 B2 .Price¦SUM .Price¦A1# .Price¦A:B .Price¦A1 @B1¦@A1 @B1¦A1 @B1.Price¦@A1 @B1.Price¦@A1:@B1¦A1 @B1#¦A1 @B1 C1¦A1 @"a"¦A1#(1)¦Orders[Qty](1)¦Orders(1)¦#REF!(1)¦#REF!(1)(2)¦#REF!(A1):B2¦#REF!#¦#N/A(1)¦#N/A#¦{1}(1)¦"a"(1)¦50%(1)¦#REF! (1)¦@#REF!(1)¦A1:.B9[Qty]¦C:.C[Qty]¦A1:.B9 [Qty]¦R×2¦C×2¦RC÷2¦R1C1×2¦R1×2¦Rx×2¦R²¦RC§¦R1C1²¦R_×2¦Data!R×2¦LET(r,1,r×2)¦LET(r,1,r × 2)¦R1C1:A1¦A1:R1C1¦A1 .5¦{1,2} .5¦1 .5¦'R×2'!A1¦R×2!A1¦'C²'!A1¦C²!A1¦Jan:C²!A1¦A1:B.:B¦A1:B:.B¦Data!A1:1:.2¦$A$1:$B.:.$B¦C3:A1.:B9¦A1:Data!A1:.B9¦A1:B2:A1.:B9¦$A$1..B2×2¦RC:Orders¦1E3.Price¦[Qty]é¦A1 .Price(1)¦(A1).Price()¦INDEX(A1:A9,1).Price(1)¦(A1).[a b](1)¦2024Q1!A1¦2024Q1!TaxRate¦2024Q1!A:A¦2024Q1!1:2¦2024Q1:2024Q4!A1¦Data:2024Q4!A1¦2024Q1:Data!A1¦SUM(2024Q1:2024Q4!B2)¦2024:2024Q1!A1¦2024Q1:2024!A1¦Data:2024!A1¦2024Q1:1E3!A1¦1+2024Q1!A1¦A1 2024Q1!A1¦'2024Q1'!A1¦2024q1!a1¦2024Q1!Orders[Qty]¦2024Q1!$A$1:$B$2¦A1:2024Q1!B2¦2024Q1! A1¦2024Q1 !A1¦2024 Q1!A1¦2024!A1¦2024:2025!A1¦2×Data!A1¦1+2×Data!A1¦A1×Data!A1¦1×Data!A1¦1 ×Data!A1¦1.5×Data!A1¦2÷Data!A1¦2024Q1:2×Data!A1¦2×Data:Data!A1¦2024Q1¦2024Q1×2¦2024×Q1¦2024Q1!A1×2024Q1!A1¦2024Q1!Here¦2024Q1!#REF!¦(2024Q1!A1)¦(2024Q1:2024Q4!A1)¦@2024Q1!A1¦2024Q1!A1#¦2024Q1!A1.Price¦2024Q1!A1:.B9¦1.5x!A1¦1E3x!A1¦1E3!A1¦1.5!A1¦007!A1¦2024.!A1¦2024.Q1!A1¦1_000!A1¦1é!A1¦2024Q1!SUM(1)¦2024Q1!MyFn(1)`,
);
/** Arguments that have to be cells: one formula that Excel refuses for each function that has some, and what it takes there. */
const ARGUMENTS = split(
  String.raw`AGGREGATE(9,4,A1,A2,A3*1)¦AREAS(A1*1)¦AVERAGEIF(YEAR(A1:A9),2024,B1:B9)¦AVERAGEIFS(A1:A9,YEAR(B1:B9),2024)¦CELL("row",A1*1)¦COLUMN(1)¦COUNTBLANK(A1:A9&"")¦COUNTIF(UPPER(A1:A9),"X")¦COUNTIFS(YEAR(A1:A9),2024)¦COUNTIFS(A1:A9,1,YEAR(B1:B9),2024)¦DAVERAGE(A1:B9*1,1,A1:B9)¦DCOUNT(A1:B9*1,1,A1:B9)¦DCOUNTA(A1:B9*1,1,A1:B9)¦DGET(A1:B9*1,1,A1:B9)¦DMAX(A1:B9*1,1,A1:B9)¦DMIN(A1:B9*1,1,A1:B9)¦DPRODUCT(A1:B9*1,1,A1:B9)¦DSTDEV(A1:B9*1,1,A1:B9)¦DSTDEVP(A1:B9*1,1,A1:B9)¦DSUM(A1:B9*1,1,A1:B9)¦DVAR(A1:B9*1,1,A1:B9)¦DVARP(A1:B9*1,1,A1:B9)¦FORMULATEXT("A1")¦ISFORMULA(1)¦MAXIFS(A1:A9*2,B1:B9,1)¦MINIFS(A1:A9,B1:B9*1,1)¦OFFSET(A1*1,1,1)¦PHONETIC(A1&A2)¦RANK(1,{1,2,3})¦RANK.AVG(1,{1,2,3})¦RANK.EQ(1,{1,2,3})¦ROW(1)¦SUBTOTAL(9,A1:A9*1)¦SUMIF(YEAR(A1:A9),2024,B1:B9)¦SUMIF(A1:A9,2024,B1:B9*2)¦SUMIFS(A1:A9*2,B1:B9,1)¦COUNTIF(,1)¦COUNTIF(-@A1,1)¦COUNTIF(A1.Price,1)¦COUNTIF((A1:A9*1),1)¦COUNTIF(SUM,1)¦COUNTIF((A1:A9),1)¦COUNTIF(#REF!,1)¦COUNTIF(IF(TRUE,A1:A9*1),1)¦COUNTIF(INDEX(A1:B9,0,1),1)¦COUNTIF(OFFSET(A1,0,0,9,1),1)¦COUNTIF(INDIRECT("A1:A9"),1)¦COUNTIF(CHOOSE(1,A1:A9,B1:B9),1)¦COUNTIF(XLOOKUP(1,A1:A9,B1:B9),1)¦COUNTIF(TaxRate,1)¦COUNTIF(MyFn(1),1)¦COUNTIF(Orders[Qty],1)¦COUNTIF(@A1:A9,1)¦COUNTIF(@-A1,1)¦COUNTIF(A1#,1)¦COUNTIF((A1:A2,B1:B2),1)¦COUNTIF(A1:.A9,1)¦COUNTIF(Data!A1:A9,1)¦LET(x,A1:A9*1,COUNTIF(x,1))¦COUNTIF(LAMBDA(x,x)(A1:A9),1)¦AGGREGATE(14,6,A1:A9/B1:B9,1)¦SUMPRODUCT((YEAR(A1:A9)=2024)*B1:B9)¦ROW()¦COUNTIF(A1:A9,)¦_xlfn.COUNTIFS(YEAR(A1:A9),2024)¦_xlfn.COUNTIFS(A1:A9,2024)¦_xlfn.IFERROR(A1)¦_xlfn.IFERROR(A1,1)¦_xlfn.IFERROR(A1,1,1)¦COUNTIF(A1:.A9.Price,1)¦SUM(A1:.A9.Price)`,
);

/** What a reference has in it, and what stands close to that. The shorter lists are for longer references. */
const FEW = split(
  "A1¦1¦Data¦'My sheet'¦Orders[Qty]¦TaxRate¦[1]Data¦[Prices.xlsx]¦3..Data¦S3¦n",
);
const MORE = [
  ...FEW,
  ...split(
    "A1:B2¦A¦2022¦Orders¦[Prices.xlsx]Data¦'Data:S3'¦[Qty]¦N¦DAY¦A1.¦3.¦.B2¦.Data",
  ),
];
const PIECES = [
  ...MORE,
  ...split(
    String.raw`#REF!¦A1#¦SUM(A1)¦(A1)¦SUM¦"x"¦{1}¦TRUE¦@A1¦-A1¦A1.Price¦$A$1¦$1¦1.5¦.3¦[@Qty]¦[1]¦'[Prices.xlsx]Data'¦#N/A¦TaxRate.[a b]¦LET(x,A1,x)¦LAMBDA(x,x)(A1)¦R1C1¦r¦1E3¦007¦2024Q1¦'2022'`,
  ),
];
/** All ways to put so many of these pieces one behind the other with these signs between them. */
const chains = (
  many: number,
  pieces: ReadonlyArray<string>,
  signs: ReadonlyArray<string>,
): ReadonlyArray<string> =>
  many === 1
    ? pieces
    : chains(many - 1, pieces, signs).flatMap((start) =>
        signs.flatMap((sign) =>
          pieces.map((piece) => `${start}${sign}${piece}`),
        ),
      );
/** Words with points, and what can follow them. */
const POINTED = split("A1¦A¦1¦x¦TaxRate¦R1C1¦TRUE¦SUM¦Orders¦Data").flatMap(
  (word) =>
    split(".¦.E1¦.E1.5¦.5¦.x¦.1E3¦..x¦.x.y¦.[a b]").flatMap((field) =>
      split("¦(1)¦(1)(1)¦(1)(1)(1)¦(1)#¦(1).x¦(1):A1¦ A1¦:A1¦#¦%").map(
        (end) => `${word}${field}${end}`,
      ),
    ),
);
/**
 * References in which a sheet, a cell, a table, a name or another workbook stands where something else belongs: before, between and
 * behind a `!`, a colon, a blank and the others. Most of them mean nothing.
 */
export const MISPLACED: ReadonlyArray<string> = [
  ...new Set([
    ...[
      ...POINTED,
      ...chains(2, PIECES, ["!", ":", " ", ",", "×", ":.", "."]),
    ].flatMap((text) => [text, `SUM(${text})`]),
    ...chains(3, MORE, ["!", ":", " "]).map((text) => `SUM(${text})`),
    ...chains(4, FEW, ["!", ":"]).map((text) => `SUM(${text})`),
  ]),
];

/** Columns with the letters of a function, a word or a row. `L` and `l` in the patterns stand for one. */
const LETTERS =
  "N T DB FV IF LN NA OR PI PV ABS AND ASC COS COT CSC DAY DDB ERF EXP GCD IFS INT IRR LCM LEN LOG MAP MAX MID MIN MOD NOT NOW NPV ODD PHI PMT ROW RRI RSQ RTD SEC SIN SLN SUM SYD TAN VAR VDB LET R C A XFD".split(
    " ",
  );
const PATTERNS = split(
  String.raw`SUM(L:L)¦SUMIFS(Data!L:L,Data!A:A,A1)¦COUNTIF($L:$L,L2)¦COUNTIF(l:$l,$l2)¦INDEX(L:L,MATCH(A1,A:A,0))¦SUM(L2:INDEX(L:L,5))¦SUM(INDEX(L:L,2):L5)¦FILTER(L2:L5,L2:L5<>"")¦SUMPRODUCT(--(L:L=1),M:M)¦SUM((L:L,A:A))¦SUM(L:L 2:5)¦LET(L,1,L+1)¦LET(x,L:L,SUM(x))¦MAP(A1:A3,LAMBDA(L,L*2))¦@L:L¦SUM(-L:L)¦SUM(L:L%)¦SUM(L:L*2)¦SUM(L:L^2)¦L1#¦SUM('My sheet'!L:L)¦SUM(Jan:Feb!L:L)¦SUM(L:L,L:L)¦SUM(IF(L:L="",1,2))¦SUM(L:.L)¦SUM(N!L:L)¦SUM(L:L:A:A)¦SUM(L1:L1:L9)¦MyFn(L1)¦SUM(L:L L2)¦LET(L,L1,SUM(L:L9))¦LET(L,L1,SUM(L9:L))¦Orders[Qty]+L1¦SUM(L:L)+SUM(L1:L)¦SUM(L:L)&L¦AVERAGE(XFD:L)¦SUM(T!L2:DAY!L2)`,
);

/** Names that a variable can have, and some that it can't. */
const NAMED = split(
  "a1¦q1¦q2¦q3¦x1¦x2¦y1¦y2¦z9¦e1¦e2¦col1¦row1¦val1¦rng1¦tbl1¦tmp1¦sum1¦day1¦n1¦t1¦fy24¦tax24¦tax2024¦abc123¦xfd1¦xfe1¦r1¦c1¦r2¦c2¦rc1¦r1c1¦rr1¦cc1¦r¦c¦rc¦cr¦r_¦c_¦rx¦cx¦r0¦c0¦r1x¦c1x¦r1_¦c1_¦rc2x¦a.1¦v1.2¦_1¦_r¦a1b¦ab12c¦p10¦p90¦step1¦step2¦total1¦h1¦w1¦dt1¦str1¦arr1¦arr2¦list1¦int1¦log10¦log2¦atan2¦bin2¦hex2¦dec2¦x01¦x0¦a01¦$a¦a$¦1a¦é1¦år1¦α¦β¦x'¦x#¦αβ1¦ñ",
);

/** Characters that show as a blank or as nothing, and where `_` stands in the places, one of them. */
const BLANKS = split(
  "‹9›¦‹d›¦‹d›¶¦¶¦¶¶¦¶‹9›¦¶    ¦‹b›¦‹c›¦‹a0›¦‹2003›¦‹2009›¦‹3000›¦‹200b›¦‹feff›¦‹ad›¦‹2028›¦‹85›",
);
const PLACES = split(
  String.raw`SUM(_A1,B1)¦SUM(A1,_B1)¦SUM(A1_,B1)¦SUM(A1,B1_)¦A1_+B1¦A1+_B1¦_SUM(A1)¦SUM(A1)_¦IF(A1,_"a",_"b")¦SUM(A1:A3_A2:A5)¦LET(x,1,_x)¦LET(_x,1,x)¦LET(x,_1,_y,_2,_x+y)¦"a_b"¦SUM(_)¦NOW(_)¦SUM_(A1)¦SUM(A1:_A2)¦SUM(A1_:A2)¦Data!_A1¦Data_!A1¦-_A1¦@_A1¦{1,_2}¦{1;_2}¦Orders[_[Qty]_]¦Orders[[#All],_[Qty]]¦Orders[[Qty]:_[DAY]]¦Orders[[Qty]_:[DAY]]¦Orders[_Qty]¦Orders_[Qty]¦A1_%¦A1_#¦A1=_B1¦A1<_>B1¦A1>_=B1¦SUM(A1_B1)¦LAMBDA(x,_x)(1)¦LAMBDA(x,x)_(1)¦(A1_)¦(_A1)¦SUM((A1,_B1))¦TRUE_¦1_+1¦1_1`,
);

/** What stands in the brackets behind the table `Signs`. */
const COLUMNS = split(
  String.raw`Qty¦[Qty]¦a@b¦a'@b¦[a@b]¦@c¦'@c¦[@c]¦['@c]¦a#d¦a'#d¦[a#d]¦[a'#d]¦#e¦'#e¦['#e]¦[#e]¦a'f¦a''f¦[a''f]¦a[g]¦a'[g']¦[a'[g']]¦a,h¦[a,h]¦a:i¦[a:i]¦a j¦[a j]¦ k¦[ k]¦l ¦[l ]¦a"m¦[a"m]¦a]n¦a']n¦a.o¦[a.o]¦'#Data¦['#Data]¦#Data¦[#Data]¦a_p¦q=r¦[q=r]¦'[s¦['[s]¦t(u)¦[t(u)]¦v‹a0›w¦[v‹a0›w]¦2x¦TRUE¦a;y¦[a;y]¦'Qty¦Q'ty¦'a_p¦@Qty¦@[Qty]¦@a j¦@[a j]¦@ Qty¦@ [Qty]¦@a@b¦@[a@b]¦@[@c]¦@['@c]¦@@c¦@'@c¦@a'#d¦@[a'#d]¦@a_p¦@[a_p]¦@[Qty]:[a j]¦@[ k]¦@ k¦@#Headers¦@[#Headers]¦@[Qty],[a j]¦[Qty],[a j]¦[#Headers],[Qty],[a j]¦[#Data],[#Totals],[Qty]¦[#Headers],[#Totals]¦[#All],[Qty]¦[#All],[#Data]¦[#This Row],[Qty]:[a j]¦[#This Row]¦#This Row¦#this row¦#ALL¦[#headers],[qty]¦[QTY]:[A J]¦[Qty]:[Qty]¦[a j]:[Qty]¦[Qty]:[a j]:[a_p]¦[Qty],[#Headers]¦[[Qty]]¦[Qty¦Qty]`,
);

/** What a table says about itself. It stands in a cell of the table `Mine`. */
const OWN = split(
  String.raw`[@Qty]¦[Qty]¦[@N]¦[N]¦SUM([N])¦[@[Unit price]]¦[Unit price]¦[[Unit price]]¦[@[N]:[DAY]]¦[[N]:[DAY]]¦SUM([@[Qty]:[DAY]])¦[#Headers]¦[[#Headers],[N]]¦[[#All],[N]]¦[#All]¦[@]¦[#This Row]¦[[#This Row],[N]]¦[@N]*N1¦SUM(INDEX([N],1):[@N])¦SUM(Mine[[#Headers],[N]]:[@N])¦[@DAY]-DAY([@N])¦LET(n,[@N],n)¦LET(n,[@N],q,[@Qty],n*q)¦[@A'#]¦[@It''s]¦[@R]¦[@r]¦IF([@N]="","",[@N])¦SUMIFS([Qty],[N],[@N])¦COUNTIF([N],[@N])>1¦[@Qty]*[@[Unit price]]¦XLOOKUP([@N],Orders[N],Orders[Qty])¦Mine[@N]¦Mine[[#This Row],[N]]¦Mine[@[Unit price]]¦Mine[N]¦[@N]%¦-[@N]¦[@N]&"x"¦([@N])¦@[N]¦[@ N ]¦[@[ N ]]¦[ @N]¦[ @ [N] ]¦ROW()-ROW([#Headers])¦OFFSET([@N],-1,0)¦[@N]:[@DAY]¦SUM([@N]:[@DAY])¦[@N] [N]¦MAP([N],[DAY],LAMBDA(n,d,n+d))¦REDUCE(0,[N],LAMBDA(a,n,a+n))¦SUBTOTAL(103,[@N])¦RANK([@N],[N])¦TEXT([@DAY],"yyyy")&"-"&[@N]`,
);

/** Names that differ in one letter, which is written in several ways. Excel takes some of them for the same. */
export const SPELLED = split(
  "a¦A¦ä¦a‹308›¦e¦é¦e‹301›¦ệ¦e‹323›‹302›¦e‹302›‹323›¦å¦a‹30a›¦‹212b›¦ß¦ss¦SS¦ẞ¦æ¦ae¦Æ¦ø¦o‹338›¦ö¦œ¦oe¦ı¦i¦I¦İ¦ſ¦s¦σ¦ς¦Σ¦α‹301›¦ά¦й¦и‹306›¦が¦か‹3099›¦ｶ¦カ¦한¦‹1112›‹1161›‹11ab›¦أ¦ا‹654›¦שׁ¦ש‹5c1›¦‹ad›¦‹200b›¦‹200d›¦²¦2¦①¦Ａ¦ﬁ¦fi¦µ¦μ¦‹2126›¦Ω¦ǆ¦ǅ¦dž",
).map((letter) => `${letter}x`);

export interface Formula {
  readonly text: string;
  /** Whether it stands in the table `Mine`. */
  readonly own: boolean;
}
const all = (own: boolean, texts: ReadonlyArray<string>) =>
  [...new Set(texts)].map((text): Formula => ({ text, own }));

export const LIST: ReadonlyArray<Formula> = [
  ...all(false, [
    ...EVERYDAY,
    ...CELLS,
    ...CALLS,
    ...EMPTY,
    ...TABLES,
    ...YEARS,
    ...CLOSE,
    ...ARGUMENTS,
    ...NAMED.flatMap((name) => [
      `LET(${name},1,${name}+1)`,
      `LAMBDA(${name},${name}+1)(1)`,
    ]),
    ...BLANKS.flatMap((blank) =>
      PLACES.map((place) => place.replaceAll("_", blank)),
    ),
    ...LETTERS.flatMap((letters) =>
      PATTERNS.map((pattern) =>
        pattern
          .replace(/(?<![A-Za-z])L(?![A-Za-z(])/g, letters)
          .replace(/(?<![A-Za-z])l(?![A-Za-z(])/g, letters.toLowerCase()),
      ),
    ),
    ...COLUMNS.map((column) => `SUM(Signs[${column}])`),
  ]),
  ...all(true, OWN),
];

// ---- Random ones

const VALUES = split(
  '1¦2.5¦.5¦5.¦007¦1E3¦1.E5¦TRUE¦true¦"a"¦"["¦"a""b"¦"a‹d›‹a›b"¦"‹9›"¦{1,2;3,4}¦{ 1 , 2 }¦{true}¦{"a",-1}¦#N/A¦#REF!',
);
const CELLED = split(
  "A1¦$B$2¦b3¦A1:B2¦B:C¦2:3¦Data!A1¦'My sheet'!B2:C3¦Data:S3!A1¦[Prices.xlsx]Data!B1¦'Data'!A1¦'It''s'!A1¦Data! A1¦XFD1048576¦A1048577¦R1C1¦RC¦R¦C1¦R0¦B1:.B9¦B.:B¦2.:.3¦A1..B2¦$A$1..B2",
);
const NAMES = split(
  "TaxRate¦Q1.Sales¦[Prices.xlsx]!Rate¦Prices.xlsx!Rate¦Data!Here¦Here¦nobody¦_x¦é¦a.b¦a\\b¦x?¦MyFn¦områder",
);
const TABLED = split(
  "Orders¦Orders[Qty]¦Orders[@Qty]¦Orders[[#All],[Two words]]¦Orders[[Qty]:[a_b]]¦Prices[#Headers]¦Orders[@]¦Orders['[x']]¦Orders[ Qty ]¦Orders[[#Headers],[#Data]]¦Orders[]",
);
const FUNCTIONS = split(
  "SUM¦sum¦XLOOKUP¦NOBODY¦TEXTJOIN¦LOG10¦T.TEST¦STDEV.S¦OR¦IF",
);

/** Names for variables. Most of them mean something else too: a cell, a row, a function, a name of the workbook or a table. */
const VARIABLES = split(
  "v¦q¦w¦z¦x?¦sum¦day¦max¦Year¦rows¦text¦filter¦SORT¦len¦let¦n¦t¦log10¦copy¦TaxRate¦taxrate¦Orders¦nobody¦é¦É¦r¦c¦R¦rc¦r1c1¦r0¦r_¦x1¦q1¦col1¦a.b¦true¦ß¦ss¦x²¦_¦\\¦1a¦$v",
);
/** Functions without their brackets, as `BYROW` and a variable take them. */
const HANDED = split(
  "SUM¦sum¦LEN¦YEAR¦Rows¦TEXT¦FILTER¦SORT¦T¦N¦XLOOKUP¦T.TEST¦LOG10¦LET¦TRUE¦NETWORKDAYS.INTL¦HSTACK(SUM,LEN)¦(MAX)¦CHOOSE(2,SUM,AVERAGE)¦LAMBDA(SUM)()",
);

/** Letters of a column. Most of them are a function, a name of the workbook, a table or a variable too. */
const LETTERED = split("N¦n¦DAY¦Q¦MAX¦T¦AB¦XFD¦XFE¦$N¦TRUE¦3");
const BEFORE = split(
  "¦¦¦¦¦¦¦¦Data!¦Data!¦Data:S3!¦[Prices.xlsx]Data!¦[Prices.xlsx]!",
);
const JUMBLE = split(
  "[¦]¦'¦\"¦(¦)¦{¦}¦#¦@¦!¦:¦,¦ ¦.¦$¦A1¦B2¦B¦2¦1.5¦a¦TaxRate¦Orders¦Data¦[Qty]¦[#This Row]¦#REF!¦+¦-¦%¦é¦E¦\\¦?¦_¦;¦=¦<¦>¦R1C1¦TRUE¦..¦×¦(1)¦‹9›¦r",
);
const ITEMS = split("#All¦#Data¦#Headers¦#Totals¦#This Row¦#headers¦#");

/** Random formulas. Most have their parts where they could stand, and the others are a heap of signs. */
export function randomFormulas(
  roll: (below: number) => number,
  count: number,
): ReadonlyArray<Formula> {
  const pick = (words: ReadonlyArray<string>) =>
    words[roll(words.length)] ?? "";

  const lettered = () => {
    const one = () => pick(BEFORE) + pick(LETTERED);
    const two = () =>
      one() + pick([":", ":", ":", ".:", ":.", ".:.", " : ", ".."]);
    return (
      (roll(3) > 0 ? two() : "") +
      one() +
      pick(["", "", "", "(1)", "[Qty]", "1", ":A1"])
    );
  };

  /** Brackets behind a table, most of them as Excel wants them. */
  const bracketed = (own: boolean) => {
    const [name, columns] = own
      ? (["Mine", ["Qty", "N", "R", "A#", "It's", "Unit price"]] as const)
      : roll(2) === 0
        ? (["Orders", ODD] as const)
        : (["Signs", SIGNS] as const);
    const blank = () => pick(["", "", "", "", " ", "  ", "\n", "\t"]);
    const column = () => {
      const written = pick(columns).replace(/['#[\]@]/g, (sign) =>
        roll(8) === 0 ? sign : `'${sign}`,
      );
      const cased = roll(4) === 0 ? written.toUpperCase() : written;
      return roll(8) === 0 ? ` ${cased}` : cased;
    };
    const item = () => `[${pick(ITEMS)}]`;
    const some = () =>
      `[${column()}]${roll(3) === 0 ? `${blank()}:${blank()}[${column()}]` : ""}`;
    const inside = pick([
      column(),
      some(),
      `@${column()}`,
      `@${blank()}${some()}`,
      `${item()}${blank()},${blank()}${some()}`,
      `${some()},${item()}`,
      `${some()},${item()},${item()}`,
      `${column()},${item()}`,
      `${pick(["", "@"])}${column()}${blank()}:${blank()}[${column()}]`,
      `${pick(["", "@"])}[${column()}]${blank()}:${blank()}${column()}`,
      `@${column()}:${column()}`,
      `${item()},${item()},${some()}`,
      pick(ITEMS),
      "@",
    ]);
    return `${own && roll(3) > 0 ? "" : name}[${blank()}${inside}${blank()}]`;
  };

  /** `known` are the variables around it. */
  function likely(
    depth: number,
    own: boolean,
    known: ReadonlyArray<string> = [],
  ): string {
    const inside = (...more: ReadonlyArray<string>) =>
      likely(depth - 1, own, [...known, ...more]);
    const values = [
      ...(known.length > 0
        ? [
            () => pick(known),
            () => pick(known),
            () => `${pick(known)}(A1)`,
            () => `(${pick(known)})(A1)`,
          ]
        : []),
      () => pick(HANDED),
      () => pick(VALUES),
      () => pick(CELLED),
      () => pick(CELLED),
      () => pick(NAMES),
      () => pick(TABLED),
      () => bracketed(own),
      lettered,
      lettered,
    ];
    const calls = [
      () => `${pick(FUNCTIONS)}(${inside()},${inside()})`,
      () => `INDEX(${inside()},1)`,
      () => `(${inside()})`,
      () => `(${inside()})(${inside()})`,
      () => {
        const name = pick(VARIABLES);
        return `LET(${name},${inside()},${name}${pick(["", `+${name}`, "#", ":A1", "..B2", ".Price", ".[a b]", "(A1:A2)", " ×2"])})`;
      },
      () => {
        const [first, second] = [pick(VARIABLES), pick(VARIABLES)];
        return `LET(${first},${inside()},${second},${inside(first)},${inside(first, second)})`;
      },
      () => `IF(,${inside()},)`,
      () => {
        const [first, second] = [pick(VARIABLES), pick(VARIABLES)];
        return `LAMBDA(${first},[${second}],${inside(first, second)}+${first})(${inside()})`;
      },
      () => {
        const name = pick(VARIABLES);
        return `MAP(A1:A2,LAMBDA(${name},${inside(name)}))`;
      },
      () => {
        const name = pick(HANDED).replace(/\W.*/, "");
        const variable = name.toLowerCase();
        return `LET(${variable},${name}(${inside()}),${inside(variable)})`;
      },
      () => `GROUPBY(A2:A4,B2:B4,${inside()})`,
      () => `${pick(["BYROW", "BYCOL", "MAP"])}(A1:B2,${pick(HANDED)})`,
      () =>
        `${pick(["CHOOSE(2,", "IF(1,"])}${pick(HANDED)},${pick(HANDED)})(A1:A9)`,
    ];
    const kinds = depth > 0 ? [...values, ...calls] : values;
    let formula = kinds[roll(kinds.length)]?.() ?? "";
    if (roll(6) === 0) formula = pick(["@", "-", "+", "@@", "- "]) + formula;
    if (roll(6) === 0)
      formula += pick(["#", "%", ".Price", ".[a b]", ".A1", "##", " %"]);
    if (depth > 0 && roll(2) === 0)
      formula +=
        pick(split(":¦ ¦,¦+¦*¦&¦=¦<>¦>=¦^-¦ : ¦¶+¦..¦×¦ × ¦ ÷")) + inside();
    return formula;
  }

  /** The formula as it comes from a page or from another program. */
  const copied = (formula: string) => {
    const at = roll(formula.length + 1);
    switch (roll(12)) {
      case 0:
        return (
          formula.slice(0, at) + pick(BLANKS.slice(0, 12)) + formula.slice(at)
        );
      case 1:
        return formula.replaceAll(",", pick([",\r\n", ",\t", ", ", ",\r"]));
      case 2:
        return formula.replace(":", "..").replace("*", "×").replace("/", "÷");
      default:
        return formula;
    }
  };

  const made = Array.from({ length: count }, (_, i): Formula => {
    const own = i % 16 === 0;
    return {
      text:
        roll(4) > 0
          ? copied(likely(roll(4) === 0 ? 2 : 1, own))
          : Array.from({ length: 1 + roll(7) }, () => pick(JUMBLE)).join(""),
      own,
    };
  });
  return [...new Map(made.map((one) => [one.text, one])).values()];
}
