import pandas as pd
import os
import hashlib

filepath = r"C:\Users\ngand\Downloads\Students.xlsx"
course_filepath = r"C:\Users\ngand\Downloads\Course.xlsx"
login_filepath = r"C:\Users\ngand\Downloads\Login.xlsx"
prof_filepath = r"C:\Users\ngand\Downloads\Professor.xlsx"


class Student:
    def __init__(self, firstname, lastname, email_address, courses_id, grades, marks):
        self.firstname = firstname
        self.lastname = lastname
        self.email_address = email_address
        self.courses_id = courses_id
        self.grades = grades
        self.marks = marks


class CheckMyGrade:
    def __init__(self):
        if os.path.exists(filepath):
            self.df = pd.read_excel(filepath)
        else:
            # create a new DataFrame if file doesn’t exist
            self.df = pd.DataFrame(columns=["firstname", "lastname", "email_address", "courses_id", "grades", "marks"])
        self.students = []

    def display_records(self, email_address):
        if email_address in self.df["email_address"].values:
            row = self.df.loc[self.df["email_address"] == email_address]  # printing row based off student's email
            print("\nSTUDENT RECORD")
            print(row.to_string(index=False))
        else:
            print("That is not a valid email address.")

    def add_new_student(self, firstname, lastname, email_address, courses_id, grades=None, marks=None):
        student = Student(firstname, lastname, email_address, courses_id, grades, marks)
        new_row = pd.DataFrame([{
            "email_address": student.email_address,
            "firstname": student.firstname,
            "lastname": student.lastname,
            "courses_id": student.courses_id,
            "grades": student.grades,
            "marks": student.marks
        }])

        self.df = pd.concat([self.df, new_row], ignore_index=True)
        self.df.to_excel(filepath, index=False) # saving changes to excel
        print(f"{firstname} {lastname} has been added to {courses_id}")

    def delete_new_student(self, email_address):
        if email_address in self.df["email_address"].values:
            self.df = self.df[self.df["email_address"] != email_address]  # true if email doesn't match the inputted email
            self.df.to_excel(filepath, index=False)  # saving changes to excel
            print(f"{email_address} has been deleted.")
                
        else:
            print("That is not a valid email address")

    def check_my_grades(self, email_address):
        if email_address in self.df["email_address"].values:
            record = self.df.loc[self.df["email_address"] == email_address, ["firstname","lastname","grades"]]  # printing student's name and grade based off their email
            print(record.to_string(index=False))  
        else:
            print("That is not a valid email address")

    def update_student_record(self, email_address):
        if email_address in self.df["email_address"].values:
            while True:
                print("What would you like to update?")
                print("1. Course ID")
                print("2. Grade")
                print("3. Marks")
                print("4. Exit")

                option = input("Enter an option: ")

                if option == "1":
                    new_course = int(input("Enter the new course ID: "))
                    self.df.loc[self.df["email_address"] == email_address, "courses_id"] = new_course
                elif option == "2":
                    new_grade = input("Enter the new grade: ")
                    self.df.loc[self.df["email_address"] == email_address, "grade"] = new_grade
                elif option == "3":
                    new_marks = input("Enter the new marks: ")
                    self.df.loc[self.df["email_address"] == email_address, "marks"] = new_marks
                elif option == "4":
                    self.df.to_excel(r"C:\Users\ngand\Downloads\Students.xlsx", index=False)  # when exitting, save changes to excel
                    print("Changes saved, returning to main menu")
                    break

        else:
            print("That is not a valid email address")

    def check_my_marks(self, email_address):
        if email_address in self.df["email_address"].values:
            record = self.df.loc[self.df["email_address"] == email_address, ["firstname","lastname","marks"]]
            print(record.to_string(index=False))
        else:
            print("That is not a valid email address")


class Course:
    def __init__(self, course_id, credits, course_name, description):
        self.course_id = course_id
        self.credits = credits
        self.course_name = course_name
        self.description = description


class CheckMyCourse:
    def __init__(self):
        if os.path.exists(course_filepath):
            self.course_df = pd.read_excel(course_filepath)
        else:
            # create a new DataFrame if file doesn’t exist
            self.course_df = pd.DataFrame(columns=["course_id","credits","course_name"])
        self.courses = []

    def display_courses(self, course_id):
        if course_id in self.course_df["course_id"].values:
            row = self.course_df.loc[self.course_df["course_id"] == course_id,["credits","course_name]"]]
            print(row.to_string(index=False))
        else:
            print("That is not a valid course ID")

    def add_new_course(self, course_id, credits, course_name, description):
        course = Course(course_id, credits, course_name, description)
        new_row = pd.DataFrame([{
            "course_id": course.course_id,
            "credits": course.credits,
            "course_name": course.course_name,
            "description": description
        }])

        self.course_df = pd.concat([self.course_df, new_row], ignore_index=True)
        self.course_df.to_excel(course_filepath, index=False)  # saving changes to excel
        print(f"{course_name} has been added")

    def delete_new_course(self,course_id):
        if course_id in self.course_df["course_id"].values:
            self.course_df = self.course_df[self.course_df["course_id"] != course_id]
            self.course_df.to_excel(course_filepath, index=False) # saving changes to excel
            print(f"{course_id} has been deleted.")
                
        else:
            print("That is not a valid course ID")

class Professor:
    def __init__(self, prof_email, prof_name, rank, course_id):
        self.prof_email = prof_email
        self.prof_name = prof_name
        self.rank = rank
        self.course_id = course_id


class ManageProfessor:
    def __init__(self):
        if os.path.exists(prof_filepath):
            self.prof_df = pd.read_excel(prof_filepath)
        else:
            # create a new DataFrame if file doesn’t exist
            self.prof_df = pd.DataFrame(columns=["prof_email", "prof_name", "rank", "course_id"])
        self.professors = []

        if os.path.exists(course_filepath):
            self.course_df = pd.read_excel(course_filepath)
        else:
            self.course_df = pd.DataFrame(columns=["course_id", "course_name", "course_description", "credits"])

    def professors_details(self, prof_email):
        if prof_email in self.prof_df["prof_email"].values:
            row = self.prof_df.loc[self.prof_df["prof_email"] == prof_email]
            print("\nPROFESSOR DETAILS")
            print(row.to_string(index=False))
        else:
            print("That is not a valid email address.")

    def add_professor(self, prof_email, prof_name, rank, course_id):
        professor = Professor(prof_email, prof_name, rank, course_id)
        new_row = pd.DataFrame([{
            "prof_email": professor.prof_email,
            "prof_name": professor.prof_name,
            "rank": professor.rank,
            "course_id": professor.course_id
        }])

        self.prof_df = pd.concat([self.prof_df, new_row], ignore_index=True)
        self.prof_df.to_excel(prof_filepath, index=False) # saving changes to excel
        print(f"{prof_name} has been added to {course_id}")

    def delete_professor(self, prof_email):
        if prof_email in self.prof_df["prof_email"].values:
            self.prof_df = self.prof_df[self.prof_df["prof_email"] != prof_email]  # true if email doesn't match the inputted email
            self.prof_df.to_excel(prof_filepath, index=False) # saving changes to excel
            print(f"{prof_email} has been deleted.")
                
        else:
            print("That is not a valid email address")

    def modify_professor_details(self, prof_email):
        if prof_email in self.prof_df["prof_email"].values:
            while True:
                print("What would you like to modify?")
                print("1. Rank")
                print("2. Course ID")
                print("3. Exit")

                option = input("Enter an option: ")

                if option == "1":
                    new_rank = int(input("Enter the new rank: "))
                    self.prof_df.loc[self.prof_df["prof_email"] == prof_email, "rank"] = new_rank
                elif option == "2":
                    new_course = input("Enter the new course ID: ")
                    self.prof_df.loc[self.prof_df["prof_email"] == prof_email, "course_id"] = new_course
                elif option == "3":
                    self.prof_df.to_excel(prof_filepath, index=False)  # saving changes to excel
                    print("Changes saved, returning to main menu")
                    break

        else:
            print("That is not a valid email address")

    def show_course_details_by_professor(self, prof_email):
        prof_row = self.prof_df.loc[self.prof_df["prof_email"] == prof_email]
        if prof_row.empty:
            print("That is not a valid email address")
            return

        # get professor info
        prof_name = prof_row.iloc[0]["prof_name"]
        course_id = prof_row.iloc[0]["course_id"]

        # find matching course
        course_row = self.course_df.loc[self.course_df["course_id"] == course_id]
        if course_row.empty:
            print(f"No course found for Professor {prof_name}.")
            return

        print(f"Course taught by {prof_name}:")
        print(course_row.to_string(index=False)) 

class Grades:
    def __init__(self, grade_id, grade, marks_range):
        self.grade_id = grade_id
        self.grade = grade
        self.marks_range = marks_range

class ManageGrades:
    def __init__(self):
        if os.path.exists(filepath):
            self.df = pd.read_excel(filepath)
        else:
            self.df = pd.DataFrame(columns=["firstname", "lastname", "email_address", "courses_id", "grades", "marks"])

    def display_grade_report(self):
        print("GRADE REPORT")
        print(self.df.to_string(index=False))

    def add_grade(self, email):
        if email not in self.df["email_address"].values:
            print("That is not a valid email address")
            return

        print("\nCurrent record:")
        print(self.df.loc[self.df["email_address"] == email, ["firstname", "lastname", "courses_id", "grades", "marks"]])

        try:
            new_marks = int(input("Enter the student's marks (0–100): "))
        except ValueError:
            print("Marks must be an integer")
            return
        # grading based off marks
        if 90 <= new_marks <= 100:
            new_grade = "A"
        elif 80 <= new_marks <= 89:
            new_grade = "B"
        elif 70 <= new_marks <= 79:
            new_grade = "C"
        elif 60 <= new_marks <= 69:
            new_grade = "D"
        elif 0 <= new_marks < 60:
            new_grade = "F"
        else:
            print("That is not valid marks.")
            return

        self.df.loc[self.df["email_address"] == email, "marks"] = new_marks
        self.df.loc[self.df["email_address"] == email, "grades"] = new_grade

        self.df.to_excel(filepath, index=False)
        print(f"Grade has been added")


    def modify_grade(self, email_address):
        if email_address in self.df["email_address"].values:
            try:
                new_marks = int(input("Enter the student's new marks (0–100): "))
            except ValueError:
                print("Marks must be an integer")
                return
            # grading based off marks
            if 90 <= new_marks <= 100:
                new_grade = "A"
            elif 80 <= new_marks <= 89:
                new_grade = "B"
            elif 70 <= new_marks <= 79:
                new_grade = "C"
            elif 60 <= new_marks <= 69:
                new_grade = "D"
            elif 0 <= new_marks < 60:
                new_grade = "F"
            else:
                print("That is not valid marks.")
                return
            self.df.loc[self.df["email_address"] == email_address, "marks"] = new_marks
            self.df.loc[self.df["email_address"] == email_address, "grades"] = new_grade

            self.df.to_excel(filepath, index=False)
            print("Changes saved")

        else:
            print("That is not a valid email address")


class LoginUser:
    def __init__(self):
        self.login_df = pd.read_excel(login_filepath)
        self.logged_in_user = None

    def login(self):
        print("LOGIN")
        email_id = input("Enter your email address: ").strip()
        password = input("Enter your password: ").strip()
        encrypted = self.encrypt_password(password)

        login = self.login_df.loc[
            (self.login_df["email_id"] == email_id) &
            (self.login_df["password"] == encrypted)
        ]

        if not login.empty:
            role = login.iloc[0]["role"]
            self.logged_in_user = {"email_id": email_id, "role": role}
            print(f"Login successful!")
            return role
        else:
            print("Invalid email or password.")
    

    def logout(self):
        if self.logged_in_user:
            print(f"You have logged out")
            self.logged_in_user = None

    def change_password(self, email):
        new_password = input("Enter your new password: ")

        new_hash = self.encrypt_password(new_password)
        self.login_df.loc[self.df['email_id'] == email, 'password'] = new_hash
        self.login_df.to_excel(self.login_df, index=False)
        print("Password has been changed")


    def encrypt_password(self, password):
        return hashlib.sha256(password.encode()).hexdigest()


def main():
    login = LoginUser()
    app = CheckMyGrade()
    prof = ManageProfessor()
    course = CheckMyCourse()
    grade = ManageGrades()

    role = login.login()
    if not role:
        return

    if role == "student":
            print("MAIN MENU")
            print("1. Display records")
            print("2. Add student")
            print("3. Delete student")
            print("4. Check grades")
            print("5. Update student record")
            print("6. Check marks")
            print("7. Exit")

            option = input("Enter an option: ")

            if (option == "1"):
                email = input("Enter student email: ")
                student = app.display_records(email)
                if student:
                    print(student)

            elif (option == "2"):
                firstname = input("Enter student's first name: ")
                lastname = input("Enter student's last name: ")
                email = input("Enter student's email: ")
                course_id = input("Enter student's course ID: ")
                app.add_new_student(firstname, lastname, email, course_id)
            elif (option == "3"):
                email = input("Enter the email address of the student you want to delete: ")
                app.delete_new_student(email)
            elif (option == "4"):
                email = input("Enter the email address of the student to check their grade: ")
                app.check_my_grades(email)
            elif (option == "5"):
                email = input("Enter the student's email address to update their records: ")
                app.update_student_record(email)
            elif (option == "6"):
                email = input("Enter the email address of the student to check their grade: ")
                app.check_my_marks(email)
            elif (option == "7"):
                login.logout()
                

    elif role == "professor":
        print("MAIN MENU")
        print("1. Professor details")
        print("2. Add professor")
        print("3. Delete professor")
        print("4. Modify professor")
        print("5. Show course details by professor")
        print("6. Add course")
        print("7. Delete course")
        print("8. Add grade")
        print("9. Modify grade")
        print("10. Exit")

        option = input("Enter an option: ")

        if option == "1":
            email = input("Enter professor email: ")
            professor = prof.professors_details(email)
            if professor:
                print(professor)
            else:
                print("Professor not found")
        elif (option == "2"):
            email = input("Enter professor's email: ")
            name = input("Enter the professor's name: ")
            rank = input("Enter the professor's rank: ")
            course_id = input("Enter professor's course ID: ")
            prof.add_professor(email, name, rank, course_id)
        elif option == "3":
            email = input("Enter the email address of the professor you want to delete: ")
            prof.delete_professor(email)
        elif option == "4":
            email = input("Enter the professor's email address to modify their details: ")
            prof.modify_professor_details(email)
        elif option == "5":
            email = input("Enter the professor's email address to show the details of their course: ")
            prof.show_course_details_by_professor(email)
        elif option == "6":
            course_id = int(input("Enter the course ID you want to add: "))
            credits = input("Enter the number of credits: ")
            course_name = input("Enter the course name: ")
            description = input("Enter the course description: ")
            course.add_new_course(course_id, credits, course_name, description)
        elif option == "7":
            course_id = int(input("Enter the course ID you want to delete: "))
            course.delete_new_course(course_id)
        elif option == "8":
            email = input("Enter the student's email address to add a grade: ")
            grade.add_grade(email)
        elif option == "9":
            email = input("Enter the student's email to modify their grade: ")
            grade.modify_grade(email)
        elif option == "10":
            exit()


if __name__ == "__main__":
    main()