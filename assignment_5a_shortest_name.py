# Program: Unit 5 Assignment (Functions) - GROUP 10, ET80363 Python Programming.
# What it does: a function receives the full names of the group members as
# parameters, compares their lengths one by one and returns the SHORTEST name.
# The result is displayed in a clear table.


def shortest_name(*names):
    """Compare full names and return the shortest one (letters only, no spaces)."""
    shortest = names[0]                                  # start with the first name
    for name in names[1:]:                               # compare with all the others
        if len(name.replace(" ", "")) < len(shortest.replace(" ", "")):
            shortest = name                              # a shorter name was found
    return shortest                                      # give the answer back


def show_table(*names):
    """Display every name with its number of letters, so the result is easy to check."""
    print(f"{'No':<4}{'Full name':<24}{'Letters':>8}")
    print("-" * 36)
    for number, name in enumerate(names, 1):
        print(f"{number:<4}{name:<24}{len(name.replace(' ', '')):>8}")
    print("-" * 36)


# ---------------- main part: the 7 members of GROUP 10 ----------------
members = ("Niyonkuru Donatien", "Ineza Cyntia", "Mbohoza Sano Nelson",
           "Ishimwe Chris", "Masengesho Hybert", "Byiringiro Germie",
           "Iradukunda Thisie")

print("=" * 36)
print("GROUP 10 - SHORTEST FULL NAME".center(36))
print("=" * 36)
show_table(*members)                  # the * unpacks the tuple into parameters
answer = shortest_name(*members)      # call the function
print("The shortest full name is:", answer)
print("Number of letters        :", len(answer.replace(" ", "")))
