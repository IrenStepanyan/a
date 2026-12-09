from config import OUTPUT_FILE, check_inputs
from reader_requests import read_requests
from reader_security import read_security 
from writer import create_report 


def main():

    check_inputs()
    request_data = read_requests() 
    security_data = read_security()
    print("a")

    create_report( 
    OUTPUT_FILE, 
    request_data, 
    security_data 
    )
    print("a")



if __name__ == "__main__":
    main()