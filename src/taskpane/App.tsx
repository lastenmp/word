import * as React from "react";
import Header from "./components/Header";
import ImageAnalyzer from "./components/ImageAnalyzer";
import { makeStyles, Divider } from "@fluentui/react-components";



interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
  },
  divider: {
    marginTop: "20px",
    marginBottom: "4px",
    paddingLeft: "20px",
    paddingRight: "20px",
  },
});

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();

  return (
    <div className={styles.root}>
      <Header logo="assets/icon-80.png" title={props.title} message="PluckText" />
      <div className={styles.divider}>
        <Divider />
      </div>
      <ImageAnalyzer />
    </div>
  );
};

export default App;
