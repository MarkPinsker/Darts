import math,sys,time, random, numpy as np
import traceback
import msvcrt
from datetime import datetime
from scipy.special  import erfinv, erf
import xlwings as xw

def calculate_score(x,y):
	theta = math.atan2(y,x)
	segmentno = int(10 * ( 1 + theta / math.pi))
	radius = math.sqrt( x*x + y*y )
	score = segmentScore[segmentno]
	multiplier = 1
	if radius < innerbullradius:                           # Bullseye
		score = 25
		multiplier =2
	elif radius < outerbullradius:                         # Outer bull
		score = 25
	elif radius > tripleinnerradius and radius < tripleouterradius:         # Triple
		multiplier = 3
	elif radius > doubleinnerradius and radius < doubleouterradius:         # Double
		multiplier = 2
	elif radius > doubleouterradius:                         # Missed the dartboard
		multiplier = 0
	score = score * multiplier 	
	return score, multiplier

def calculate_targetscore(remainingscore,ts,tm):
# see https://dartscheckoutassistant.com/the-outs/2-60/score-remaining-53/
#                  0 1 2 3 4 5 6 7 8 9 10 1 2 3 4 5 6 7 8 9  20 1 2  3  4  5  6  7  8  9 30  1  2  3  4  5  6  7  8  9 40  1  2  3  4  5  6  7  8  9 50  1  2  3  4  5  6  7  8  9 60 61 62
#	ts 			= [0,0,1,1,2,1,3,3,4,1, 5,3,6,5,7,7,8,9,9,11,10,5,11,7,12, 9,13,19,14,13,15,15,16,17,17, 3,18, 5,19, 7,20, 9,10,11,12,13,14,15,16,17,25,19,12,13,14,15,16,17,18,19,20,25,10]		
#	tm 			= [0,0,2,1,2,1,2,1,2,1, 2,1,2,1,2,1,2,1,2,1 ,2,1,2 ,1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 1, 1, 1, 1, 1, 1, 1, 1, 2, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1 , 1, 3]
	targetmultiplier = 1
	if remainingscore >= len(ts):
		targetscore = 20
		targetmultiplier = 3
	else:  				# remaining target looked up in array
		targetscore = ts[remainingscore]
		targetmultiplier = tm[remainingscore]

	return targetscore,targetmultiplier

def calculate_bestaimpoint(targetscore,targetmultiplier):
	if targetscore == 25 and targetmultiplier == 2:
		aimtheta = 0
		iaimcentre = 0
	elif targetscore == 25:
		aimtheta = 0
		iaimcentre = ( innerbullradius + outerbullradius ) / 2
	elif targetmultiplier == 2:
		aimtheta = math.pi * ( ( segmentNo[targetscore]/10 ) -0.95) # clockwise angle of centre of aim in radians with 0 downwards
		iaimcentre = ( doubleinnerradius + doubleouterradius ) / 2
	elif targetmultiplier == 3:
		aimtheta = math.pi * ( ( segmentNo[targetscore]/10 ) -0.95) # clockwise angle of centre of aim in radians with 0 downwards
		iaimcentre = ( tripleinnerradius + tripleouterradius ) / 2
	else:
		aimtheta = math.pi * ( ( segmentNo[targetscore]/10 ) -0.95) # clockwise angle of centre of aim in radians with 0 downwards
		iaimcentre = 143 - 0.4 *sd
	return aimtheta,iaimcentre

############################################################################
# Darts
############################################################################
def main():
	global sd
	global innerbullradius, outerbullradius, tripleinnerradius, tripleouterradius, doubleinnerradius, doubleouterradius
	innerbullradius= 6.35
	outerbullradius = 15.9
	tripleinnerradius = 99
	tripleouterradius = 107
	doubleinnerradius = 162
	doubleouterradius = 170
	global segmentScore, segmentNo
	segmentScore 	= [20,1,18,4,13,6,10,15,2,17,3,19,7,16,8,11,14,9,12,5] # Scores clockwise from top
	segmentNo    	= [0] * 21  


	# The formula is distance from centre = 143-0.4*sd to get a single score

	for i in range(20):
		j = segmentScore[i]
		segmentNo[j] = i
	#for i in range(21):
	#	print(i,segmentNo[i])


	nolegs = 10000               # standard deviation(mm)

	pathname = r'C:/users/mark/python/darts/dartworkbook.xlsx'
	try:
		with xw.App() as app:
			#wb = app.books.add()
			wb = app.books.open(pathname)
			sheet = wb.sheets[0]
			sheet.name='Darts'
			# Read column B, C from spreadsheet into throwing strategy
			rownum = sheet.range('A2').end('down').last_cell.row - 1
			ts = [0] * rownum
			tm = [0] * rownum
			for i in range(rownum):
				ts[i] = int(sheet.cells[i + 1,1].value)
				tm[i] = int(sheet.cells[i + 1,2].value)

			rowno=0
			columnno = 4
			sheet.cells[rowno,columnno].value = "Standard deviation"
			columnno = 5
			sheet.cells[rowno,columnno].value = "Average number of visits to checkout"	

			for sd in range(3,50):
				novisits = 0
				for leg in range(nolegs):

					# Start darts leg
					checkout = False
					remainingscore = 501

					while ( not checkout):

						previsitscore = remainingscore
						bust = False

						throw = 0
						while (throw < 3) and not bust and not checkout: 

							(targetscore,targetmultiplier) = calculate_targetscore(remainingscore,ts,tm)

							(aimtheta,iaimcentre) = calculate_bestaimpoint(targetscore,targetmultiplier)

							xaim = iaimcentre * math.cos(aimtheta)
							yaim = iaimcentre * math.sin(aimtheta)

						# Add randomness to throw

							x = xaim + sd * erfinv(2*random.random()-1)
							y = yaim + sd * erfinv(2*random.random()-1)

							(score,multiplier) = calculate_score(x,y)
							#print ("Remaingscore",remainingscore,"score",score,"multiplier",multiplier)
							remainingscore = remainingscore - score

							if ( ( remainingscore == 0 ) and ( multiplier == 2 ) ):
								checkout = True
								#columnno += 1
								#sheet.cells[rowno,columnno].value = "Checkout"

							elif ( ( remainingscore < 2 ) or ( remainingscore == 0 ) ) :
								bust = True
								remainingscore = previsitscore
								#columnno += 1
								#sheet.cells[rowno,columnno].value = "Bust"

							#columnno += 1
							#sheet.cells[rowno,columnno].value = score
							#columnno += 1
							#sheet.cells[rowno,columnno].value = remainingscore
							throw += 1

						novisits += 1
					#rowno += 1
					#columnno = 0
					#sheet.cells[rowno,columnno].value = sd
					#columnno = 1
					#sheet.cells[rowno,columnno].value = novisits / nolegs

				rowno += 1
				columnno = 4
				sheet.cells[rowno,columnno].value = sd
				columnno = 5
				sheet.cells[rowno,columnno].value = novisits / nolegs

			wb.save(pathname)
			wb.close()
	except PermissionError:
		print("Error: Close the Excel file before running the script!")
	except Exception:
		traceback.print_exc()
		time.sleep(60)
	return 0

if __name__ == "__main__":
	main()
