namespace SharpLayout
{
    public static class Util
    {
        public static Cell Colspan(this Cell cell, Column column)
        {
            cell.Colspan(column.Index - cell.ColumnIndex + 1);
            return cell;
        }

        public static double Cm(double value) => value * 72d / 2.54d;
        
        public static double Mm(double value) => value * 72d / 25.4d;
    }
}