# Program: Unit 5b Assignment (Classes and objects) - GROUP 10, ET80363.
# What it does: the class MyClassY2ETE describes ONE member of the class
# "Year 2, Electronics and Telecommunication Engineering (ETE), University of
# Rwanda, College of Science and Technology". Instances (objects) are made for
# group members; then methods of the class are called on the instances.


class MyClassY2ETE:
    """A student of the class Y2ETE."""

    # Class attributes: true for every student of the class (shared)
    programme = "Electronics and Telecommunication Engineering (ETE)"
    college = "University of Rwanda - College of Science and Technology"
    year = "Year 2"
    academic_year = "2026-2027"
    number_of_students = 0              # counts the instances that are created

    def __init__(self, full_name, reg_no, group):
        """Create a student: these values are different for every object."""
        self.full_name = full_name
        self.reg_no = reg_no
        self.group = group
        self.courses = []               # every student starts with no courses
        self.hours_studied = 0
        MyClassY2ETE.number_of_students += 1

    def introduce(self):
        """The student introduces himself or herself."""
        print(f"I am {self.full_name} ({self.reg_no}), {self.year} {self.programme},")
        print(f"   {self.college}, group {self.group}.")

    def register_course(self, course):
        """Add a course to the list of courses of this student."""
        self.courses.append(course)
        print(f"{self.full_name} registered for: {course}")

    def study(self, hours):
        """Add study hours (for example hours spent writing Python code)."""
        self.hours_studied += hours
        print(f"{self.full_name} studied {hours} hour(s). Total: {self.hours_studied}")

    def summary(self):
        """Show a clear summary of the student."""
        print("-" * 58)
        print(f"Name    : {self.full_name}")
        print(f"Reg. No : {self.reg_no}      Group: {self.group}")
        print(f"Courses : {', '.join(self.courses) if self.courses else 'none yet'}")
        print(f"Hours   : {self.hours_studied}")
        print("-" * 58)


# ---------------------------- main part ----------------------------
print("=" * 58)
print("CLASS MyClassY2ETE - INSTANCES AND METHODS".center(58))
print("=" * 58)

# Make instances (objects) from the class: at least two
student1 = MyClassY2ETE("Niyonkuru Donatien", "225051725", "GROUP 10")
student2 = MyClassY2ETE("Ineza Cyntia", "225057198", "GROUP 10")
student3 = MyClassY2ETE("Mbohoza Sano Nelson", "225086151", "GROUP 10")

# Call methods of the class on the instances
student1.introduce()
student2.introduce()
print()
student1.register_course("ET80363 Python Programming")
student1.register_course("UR-CST Library Portal mini-project")
student2.register_course("ET80363 Python Programming")
student1.study(3)
student2.study(2)
student1.study(4)
print()
student1.summary()
student2.summary()
student3.summary()
print("Students created from the class:", MyClassY2ETE.number_of_students)
print("Same programme for everybody   :", student1.programme == student2.programme)
