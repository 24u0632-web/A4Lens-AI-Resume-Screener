
from sentence_transformers import SentenceTransformer, util

print("Loading local AI model...")

model = SentenceTransformer("all-MiniLM-L6-v2")

print("AI model loaded successfully!")

sentence1 = "Experience with database management using SQL"
sentence2 = "Worked with SQLite and MySQL databases"

embeddings = model.encode(
    [sentence1, sentence2],
    convert_to_tensor=True
)

similarity = util.cos_sim(
    embeddings[0],
    embeddings[1]
)

print("\nSEMANTIC MATCHING RESULT")
print("-----------------------")

print("Sentence 1:", sentence1)
print("Sentence 2:", sentence2)

print(f"Similarity Score: {similarity.item():.4f}")
