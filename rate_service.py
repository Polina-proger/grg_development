from flask import Flask, jsonify, request


RATES = {
    "USD": 92.50,
    "EUR": 100.10,
}


app = Flask(__name__)


@app.route("/rate", methods=["GET"])
def rate():
    currency = request.args.get("currency", "").upper()

    if currency not in RATES:
        return jsonify({"message": "UNKNOWN CURRENCY"}), 400

    try:
        return jsonify({"rate": RATES[currency]}), 200
    except Exception:
        return jsonify({"message": "UNEXPECTED ERROR"}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)
