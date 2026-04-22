import json
import os

FILE = "fruits.json"

# --- LOAD FROM FILE ---
def load_fruits():
    if os.path.exists(FILE):
        with open(FILE, "r") as f:
            return json.load(f)
    return []

# --- SAVE TO FILE ---
def save_fruits():
    with open(FILE, "w") as f:
        json.dump(fruits, f, indent=4)

# --- ADD A FRUIT ---
def add_fruit(name):
    new_id = max([f["id"] for f in fruits], default=0) + 1
    fruits.append({"id": new_id, "name": name})
    save_fruits()
    print(f"✅ '{name}' added with id {new_id}")

# --- REMOVE A FRUIT BY ID ---
def remove_fruit(id):
    for fruit in fruits:
        if fruit["id"] == id:
            fruits.remove(fruit)
            save_fruits()
            print(f"🗑️ Fruit with id {id} removed.")
            return
    print(f"❌ No fruit found with id {id}")

    # --- EDIT FRUIT NAME ---
def edit_fruit(id):
    for fruit in fruits:
        if fruit["id"] == id:
            print(f"Current name: {fruit['name']}")
            new_name = input("Enter new name: ")
            fruit["name"] = new_name
            save_fruits()
            print(f"✅ Fruit updated to '{new_name}'")
            return
    print(f"❌ No fruit found with id {id}")

# --- SEARCH BY ID ---
def search_fruit(id):
    for fruit in fruits:
        if fruit["id"] == id:
            print(f"✅ Found: ID {fruit['id']} - {fruit['name']}")
            return
    print(f"❌ No fruit found with id {id}")

# --- PRINT ALL FRUITS ---
def print_fruits():
    if len(fruits) == 0:
        print("⚠️ No fruits in the list.\n")
        return
    print("\nID  | Fruit")
    print("-----------")
    for fruit in fruits:
        print(f"{fruit['id']:<4}| {fruit['name']}")
    print()

# --- LOAD DATA AT STARTUP ---
fruits = load_fruits()

# --- INTERACTIVE MENU ---
while True:
    print("What do you want to do?")
    print("1. View all fruits")
    print("2. Add a fruit")
    print("3. Remove a fruit")pip install -r requirements.txt
    print("4. Search a fruit")
    print("5. Edit a fruit")  # 👈 updated
    print("6. Exit")          # 👈 updated

    option = input("\nChoose an option: ")

    if option == "1":
        print_fruits()
    elif option == "2":
        name = input("Fruit name: ")
        add_fruit(name)
    elif option == "3":
        id = int(input("Enter id to remove: "))
        remove_fruit(id)
    elif option == "4":
        id = int(input("Enter id to search: "))
        search_fruit(id)
    elif option == "5":                              # 👈 new
        id = int(input("Enter id to edit: "))       # 👈 new
        edit_fruit(id)                              # 👈 new
    elif option == "6":
        print("Goodbye! 👋")
        break
    else:
        print("❌ Invalid option, try again.\n")