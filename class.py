class Fruit:
    # Constructor - runs when you create a new fruit
    def __init__(self, id, name):
        self.id = id
        self.name = name

    # Method - an action the fruit can do
    def describe(self):
        print(f"Fruit #{self.id} is called {self.name}")

    def rename(self, new_name):
        self.name = new_name
        print(f"✅ Renamed to '{self.name}'")
        
    def to_dict(self):
        return {"id": self.id, "name": self.name}


# --- CREATE OBJECTS FROM THE CLASS ---
fruit1 = Fruit(1, "apple")
fruit2 = Fruit(2, "banana")
fruit3 = Fruit(3, "mango")

# --- USE THEIR METHODS ---
fruit1.describe()
fruit2.describe()

fruit1.rename("green apple")
fruit1.describe()

# --- ACCESS PROPERTIES DIRECTLY ---
print(f"\nFruit name: {fruit2.name}")
print(f"Fruit id: {fruit2.id}")

print(fruit1.to_dict())
