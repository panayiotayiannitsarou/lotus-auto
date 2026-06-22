import streamlit as st
import pandas as pd

from lotus_katanomi_auto_tmimata import run_allocation

st.set_page_config(
    page_title="LOTUS - Κατανομή Μαθητών",
    page_icon="🌸",
    layout="wide",
)

st.title("🌸 LOTUS - Πολυκριτηριακή Κατανομή Μαθητών")
st.caption("Ανέβασε Excel και το σύστημα υπολογίζει αυτόματα τον αριθμό τμημάτων με βάση το μέγιστο όριο μαθητών ανά τμήμα.")

with st.sidebar:
    st.header("Ρυθμίσεις")
    max_per_class = st.number_input(
        "Μέγιστος αριθμός μαθητών ανά τμήμα",
        min_value=10,
        max_value=30,
        value=25,
        step=1,
    )

    use_manual_classes = st.checkbox("Χειροκίνητος αριθμός τμημάτων", value=False)
    requested_classes = None
    if use_manual_classes:
        requested_classes = st.number_input(
            "Αριθμός τμημάτων",
            min_value=1,
            max_value=20,
            value=3,
            step=1,
        )

    st.divider()
    st.subheader("Παράμετροι αναζήτησης")
    restarts = st.number_input("Αρχικά σενάρια", min_value=1, max_value=5000, value=10, step=1)
    iterations = st.number_input("Ανταλλαγές ανά σενάριο", min_value=10, max_value=20000, value=200, step=10)
    seed = st.number_input("Seed", min_value=1, max_value=999999, value=42, step=1)

uploaded_file = st.file_uploader(
    "Ανέβασε αρχείο Excel (.xlsx)",
    type=["xlsx"],
)

if uploaded_file is not None:
    try:
        preview_df = pd.read_excel(uploaded_file)
        uploaded_file.seek(0)
        st.subheader("Προεπισκόπηση δεδομένων")
        st.dataframe(preview_df, use_container_width=True)

        st.info(
            f"Βρέθηκαν {len(preview_df)} μαθητές. "
            "Αν δεν επιλέξεις χειροκίνητο αριθμό τμημάτων, το LOTUS θα τον υπολογίσει αυτόματα."
        )

        if st.button("🚀 Εκτέλεση Κατανομής", type="primary"):
            with st.spinner("Εκτελείται πολυκριτηριακή κατανομή..."):
                result = run_allocation(
                    input_file=uploaded_file,
                    max_per_class=int(max_per_class),
                    requested_classes=int(requested_classes) if requested_classes else None,
                    restarts=int(restarts),
                    iterations=int(iterations),
                    seed=int(seed),
                )

            st.success("Η κατανομή ολοκληρώθηκε.")

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Τμήματα", result["num_classes"])
            c2.metric("Ιδανικά μεγέθη", ", ".join(map(str, result["target_sizes"])))
            c3.metric("Σπασμένες δυάδες", result["broken_pairs"])
            c4.metric("Συγκρούσεις μαζί", result["conflicts_same_class"])

            st.subheader("Στατιστικά ανά τμήμα")
            st.dataframe(result["stats_df"], use_container_width=True)

            st.subheader("Έλεγχοι")
            st.dataframe(result["checks_df"], use_container_width=True)

            st.subheader("Τελική κατανομή")
            st.dataframe(result["allocation_df"], use_container_width=True)

            st.download_button(
                label="📥 Κατέβασε το τελικό Excel",
                data=result["excel_bytes"],
                file_name="LOTUS_katanomi_output.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    except Exception as e:
        st.error("Δεν ήταν δυνατή η εκτέλεση της κατανομής.")
        st.exception(e)
else:
    st.warning("Ανέβασε πρώτα αρχείο Excel για να ξεκινήσει η κατανομή.")

st.divider()
st.caption("Το LOTUS υποστηρίζει την ανθρώπινη παιδαγωγική κρίση. Δεν την αντικαθιστά.")
